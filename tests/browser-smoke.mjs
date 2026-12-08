// Real-browser acceptance with the built-in Node WebSocket client (Node 22+).
import assert from "node:assert/strict";
import {spawn} from "node:child_process";
import {once} from "node:events";
import {access,mkdtemp,readdir,readFile,writeFile,rm} from "node:fs/promises";
import {tmpdir} from "node:os";
import {join,resolve} from "node:path";
import {createInterface} from "node:readline";
import {fileURLToPath} from "node:url";

const root=fileURLToPath(new URL("../",import.meta.url));
const scratch=await mkdtemp(join(tmpdir(),"table-studio-edge-"));
const pause=ms=>new Promise(ok=>setTimeout(ok,ms));
async function until(test){
  const end=Date.now()+30000;
  while(Date.now()<end){const value=await test();if(value)return value;await pause(70);}
  throw Error("Timed out: "+String(test));
}
async function executable(){
  if(process.env.EDGE_BINARY)return process.env.EDGE_BINARY;
  for(const dir of [process.env["ProgramFiles(x86)"],process.env.ProgramFiles].filter(Boolean)){
    for(const entry of await readdir(dir,{withFileTypes:true})){
      if(!entry.isDirectory())continue;
      const candidate=join(dir,entry.name,"Edge","Application","msedge.exe");
      try{await access(candidate);return candidate;}catch{}
    }
  }
  throw Error("Set EDGE_BINARY to the installed Edge executable.");
}
const server=spawn(process.env.STUDIO_PYTHON||"python",["-B","-X","utf8","-m","tablediff_studio","--port","0","--no-browser"],
  {cwd:root,windowsHide:true,stdio:["ignore","pipe","inherit"]});
let edge,ws;
try{
  const lines=createInterface({input:server.stdout});
  const [url]=await once(lines,"line");lines.close();
  assert.match(url,/^http:\/\/127\.0\.0\.1:\d+\/$/);
  edge=spawn(await executable(),["--headless=new","--disable-gpu","--remote-debugging-port=0","--remote-debugging-address=127.0.0.1",
    "--user-data-dir="+scratch,"--no-first-run","--disable-sync","--disable-extensions","--disable-background-networking","--disable-component-update",
    "--no-proxy-server","--host-resolver-rules=MAP * ~NOTFOUND, EXCLUDE 127.0.0.1","about:blank"],{stdio:"ignore",windowsHide:true});
  const port=await until(async()=>{try{return (await readFile(join(scratch,"DevToolsActivePort"),"utf8")).split(/\r?\n/)[0];}catch{return false;}});
  const tabs=await (await fetch("http://127.0.0.1:"+port+"/json/list")).json();
  ws=new WebSocket(tabs.find(x=>x.type==="page").webSocketDebuggerUrl);
  await once(ws,"open");
  let seq=0;
  const waits=new Map(),requests=[],errors=[];
  ws.addEventListener("message",({data})=>{
    const m=JSON.parse(data),w=waits.get(m.id);
    if(w){waits.delete(m.id);m.error?w.reject(Error(m.error.message)):w.ok(m.result);}
    if(m.method==="Network.requestWillBeSent")requests.push(m.params.request.url);
    if(m.method==="Runtime.exceptionThrown")errors.push(m.params.exceptionDetails.text);
  });
  function cdp(method,params={}){
    return new Promise((ok,reject)=>{const id=++seq;waits.set(id,{ok,reject});ws.send(JSON.stringify({id,method,params}));});
  }
  async function evalPage(expression){
    const r=await cdp("Runtime.evaluate",{expression,awaitPromise:true,returnByValue:true});
    if(r.exceptionDetails)throw Error(r.exceptionDetails.exception?.description||r.exceptionDetails.text);
    return r.result.value;
  }
  await cdp("Page.enable");await cdp("Runtime.enable");await cdp("Network.enable");
  await cdp("Emulation.setDeviceMetricsOverride",{width:1480,height:1100,deviceScaleFactor:1.5,mobile:false});
  await cdp("Page.navigate",{url});
  await until(()=>evalPage('document.querySelector("#demo")!==null'));
  await evalPage('document.querySelector("#demo").click()');
  await until(()=>evalPage('!document.querySelector("#compare").disabled'));
  await evalPage('document.querySelector("#mapping").click()');
  assert.equal(await evalPage('document.querySelector("#editor").open'),true);
  await evalPage('document.querySelector("#apply").click();document.querySelector("#compare").click()');
  await until(()=>evalPage('document.querySelector("#rows").children.length>0 && document.querySelector("#chart").naturalWidth>0'));
  for(const [k,n] of [["added","2"],["removed","1"],["modified","5"],["unchanged","2"]])
    assert.equal(await evalPage('document.querySelector("#k-'+k+'").textContent'),n);
  for(const status of ["Removed","Added","Modified","All"]){
    await evalPage('document.querySelector("[data-status='+status+']").click()');
    await until(()=>evalPage('document.querySelector("[data-status='+status+']").getAttribute("aria-pressed")==="true"'));
    if(status!=="All")assert.equal(await evalPage('[...document.querySelectorAll("#rows tr")].every(t=>t.className==="'+status+'")'),true);
  }
  await evalPage('document.querySelector("#export").click()');
  assert.equal(await evalPage('!document.querySelector("#exportmenu").hidden'),true);
  const report=await evalPage('fetch(document.querySelector("#htmlreport").href).then(r=>r.text())');
  assert.match(report,/SHA-256/);
  assert.match(await evalPage('fetch(document.querySelector("#csv").href).then(r=>r.text())'),/Absolute delta/);
  await evalPage('document.querySelector("#export").click();window.scrollTo(0,0)');
  const screenshot=(await cdp("Page.captureScreenshot",{format:"png"})).data;
  if(process.argv[2])await writeFile(resolve(process.argv[2]),Buffer.from(screenshot,"base64"));
  await cdp("Emulation.setDeviceMetricsOverride",{width:390,height:844,deviceScaleFactor:1,mobile:true});
  assert.equal(await evalPage("document.documentElement.scrollWidth<=innerWidth"),true);
  // A downloaded standalone report has its own document policy; print that document.
  await cdp("Page.navigate",{url:"about:blank"});
  await until(()=>evalPage("location.href==='about:blank' && !document.querySelector('#workspace')"));
  const tree=await cdp("Page.getFrameTree");
  await cdp("Page.setDocumentContent",{frameId:tree.frameTree.frame.id,html:report});
  const pdf=await cdp("Page.printToPDF",{preferCSSPageSize:true,printBackground:true});
  const pageCount=(Buffer.from(pdf.data,"base64").toString("latin1").match(/\/Type\s*\/Page\b/g)||[]).length;
  assert.equal(pageCount,1);
  const external=requests.filter(s=>/^https?:/.test(s)&&new URL(s).origin!==new URL(url).origin);
  assert.deepEqual(external,[]);assert.deepEqual(errors,[]);
  console.log("PASS: two demo uploads, suggested mapping, four exact row counts, SVG, four filters, CSV/HTML exports, 1 A4 page, mobile 390px.");
  console.log("Page requests: "+requests.filter(s=>s.startsWith(url)).length+" local, "+external.length+" external; "+errors.length+" uncaught JS exceptions.");
}finally{
  if(ws?.readyState===WebSocket.OPEN){
    ws.send(JSON.stringify({id:2147483647,method:"Browser.close"}));
    await Promise.race([once(ws,"close"),pause(4000)]);
  }
  if(edge && edge.exitCode===null && edge.signalCode===null){
    await Promise.race([once(edge,"exit"),pause(4000)]);
    if(edge.exitCode===null && edge.signalCode===null){
      const stop=spawn("taskkill.exe",["/PID",String(edge.pid),"/T","/F"],{windowsHide:true,stdio:"ignore"});
      await once(stop,"exit");
    }
  }
  if(server.exitCode===null && server.signalCode===null){const closed=once(server,"exit");server.kill();await closed;}
  await rm(scratch,{recursive:true,force:true,maxRetries:6,retryDelay:300});
}
