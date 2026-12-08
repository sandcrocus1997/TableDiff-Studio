"use strict";
const $=id=>document.getElementById(id);
const sides=["baseline","current"];
const state={pair:{},plan:null,info:null,result:null,status:"All",offset:0,top:8,key:"",excel:false,revision:0,pageRequest:0};
function elem(tag,value){const el=document.createElement(tag);if(value!=null)el.textContent=value;return el;}
function message(text,error=false){$("message").textContent=text;$("message").classList.toggle("error",error);}
async function api(path,data){
  const response=await fetch(path,data===undefined?{}:{method:"POST",headers:{"Content-Type":"application/json","X-Studio-Key":state.key},body:JSON.stringify(data)});
  const out=await response.json();if(!response.ok)throw Error(out.error||"Request failed.");return out;
}
function invalidate(){
  state.revision++;state.pageRequest++;state.result=null;
  $("exportmenu").hidden=true;$("export").setAttribute("aria-expanded","false");$("export").disabled=true;
  $("metric").disabled=true;$("metric").replaceChildren(new Option("Metric",""));
  $("chart").hidden=true;$("chartempty").hidden=false;$("chartfoot").hidden=true;$("excludedmetric").textContent="";
  $("issues").hidden=true;$("rows").replaceChildren();$("paging").hidden=true;$("rowempty").hidden=false;
  $("rowempty").textContent="Run a comparison to see the audit.";$("diffcount").textContent="0 records";
  for(const k of ["added","removed","modified","unchanged"])$("k-"+k).textContent="—";
}
function planSummary(){
  $("keysummary").textContent=state.plan?"Key · "+(state.plan.keys.join(" + ")||"Select a key"):"Choose two source tables";
  $("metricinfo").textContent=state.plan?state.plan.metrics.length+" numeric measures":"";
  $("mapping").disabled=!state.plan;$("compare").disabled=!state.plan?.keys.length;
}
function upload(side){const {choices,...data}=state.pair[side];return data;}
async function prepare(){
  invalidate();state.plan=null;state.info=null;planSummary();const rev=state.revision;
  for(const side of sides){$(side+"-name").textContent=state.pair[side]?.name||"Drop a table";$(side+"-meta").textContent="CSV, TSV or Excel · up to 8 MiB";const list=state.pair[side]?.choices||[];const menu=$(side+"-sheet");menu.replaceChildren(...list.map(s=>new Option(s,s)));menu.value=state.pair[side]?.sheet||"";menu.hidden=!list.length;}
  if(!sides.every(s=>state.pair[s])){message("Choose the second table to continue.");return;}
  message("Reading headers and checking candidate keys…");
  try{
    const r=await api("/api/prepare",Object.fromEntries(sides.map(s=>[s,upload(s)])));if(rev!==state.revision)return;
    state.info=r;state.plan={mapping:r.mapping,keys:r.keys,metrics:r.metrics};
    for(const side of sides){
      const info=r[side],sheet=$(side+"-sheet");
      $(side+"-meta").textContent=info.rows+" rows · "+info.columns.length+" columns · "+info.encoding;
      sheet.replaceChildren(...info.sheets.map(s=>new Option(s,s)));sheet.value=info.sheet||"";sheet.hidden=!info.sheets.length;
    }
    planSummary();message(r.keys.length?"Suggested mapping ready. Review it or compare now.":"Map the columns and select a primary key.");
  }catch(err){if(rev===state.revision)message(err.message,true);}
}
const pending={baseline:0,current:0};
async function loadFile(side,file){
  if(!file)return;
  if(file.size>8388608){message("Each file must be at most 8 MiB.",true);return;}
  const ticket=++pending[side],reader=new FileReader();
  reader.onload=async()=>{
    if(ticket!==pending[side])return;
    const data={name:file.name,content:String(reader.result).split(",")[1]};
    try{
      if(/\.xlsx$/i.test(file.name)){
        const info=await api("/api/inspect-sheets",{content:data.content});
        data.choices=info.sheets;data.sheet=info.sheets[0];
      }
      if(ticket===pending[side]){state.pair[side]=data;prepare();}
    }catch(err){if(ticket===pending[side])message(err.message,true);}
  };
  reader.onerror=()=>message("Could not read the selected file.",true);
  reader.readAsDataURL(file);
}
for(const side of sides){
  const file=$(side+"-file"),drop=$(side+"-drop");
  file.onchange=()=>{loadFile(side,file.files[0]);file.value="";};
  for(const type of ["dragenter","dragover"])drop.addEventListener(type,e=>{e.preventDefault();drop.classList.add("drag");});
  drop.ondragleave=()=>drop.classList.remove("drag");
  drop.ondrop=e=>{e.preventDefault();drop.classList.remove("drag");loadFile(side,e.dataTransfer.files[0]);};
  $(side+"-sheet").onchange=e=>{state.pair[side].sheet=e.target.value;prepare();};
}
$("demo").onclick=async()=>{
  try{
    const pair=await api("/api/demo");sides.forEach((s,i)=>{pending[s]++;state.pair[s]=pair[i];});await prepare();
  }catch(err){message(err.message,true);}
};
$("mapping").onclick=()=>{
  const tb=$("maprows");tb.replaceChildren();$("maperror").textContent="";
  for(const col of state.info.baseline.columns){
    const row=elem("tr");row.dataset.col=col;
    const select=elem("select");select.append(new Option("Ignore",""),...state.info.current.columns.map(c=>new Option(c,c)));
    select.value=state.plan.mapping[col]||"";select.setAttribute("aria-label","Map "+col);
    const key=elem("input"),metric=elem("input");key.type=metric.type="checkbox";
    key.checked=state.plan.keys.includes(col);metric.checked=state.plan.metrics.includes(col);
    key.setAttribute("aria-label","Key "+col);metric.setAttribute("aria-label","Metric "+col);
    key.onchange=()=>{if(key.checked)metric.checked=false;};metric.onchange=()=>{if(metric.checked)key.checked=false;};
    row.append(elem("td",col));for(const input of [select,key,metric]){const td=elem("td");td.append(input);row.append(td);}tb.append(row);
  }
  $("top").value=state.top;$("editor").showModal();
};
$("close").onclick=()=>$("editor").close();
$("apply").onclick=()=>{
  const mapping=Object.create(null),keys=[],metrics=[];
  for(const row of $("maprows").children){
    const col=row.dataset.col,select=row.querySelector("select"),[key,metric]=row.querySelectorAll("input");
    if(!select.value)continue;
    mapping[col]=select.value;if(key.checked)keys.push(col);if(metric.checked)metrics.push(col);
  }
  const values=Object.values(mapping),top=Number($("top").value);
  if(!keys.length||new Set(values).size!==values.length||!Number.isInteger(top)||top<1||top>50){
    $("maperror").textContent="Choose at least one key, unique column pairs, and Top-N from 1 to 50.";return;
  }
  invalidate();state.top=top;state.plan={mapping,keys,metrics};planSummary();$("editor").close();message("Mapping applied. Compare to update the audit.");
};
$("compare").onclick=async()=>{
  const rev=++state.revision;$("compare").disabled=true;message("Comparing snapshots…");
  try{
    const r=await api("/api/compare",{baseline:upload("baseline"),current:upload("current"),...state.plan,top:state.top});if(rev!==state.revision)return;
    state.result=r;state.status="All";state.offset=0;
    for(const [k,v] of Object.entries(r.counts))$("k-"+k).textContent=v.toLocaleString();
    $("metric").replaceChildren(...r.metrics.map(m=>new Option(m,m)));$("metric").disabled=!r.metrics.length;
    $("issues").hidden=!r.excluded.length;$("issuehead").textContent=r.excluded.length+" key warnings · affected keys excluded";
    $("issuetable").replaceChildren(...r.excluded.slice(0,100).map(i=>elem("li",i.side+" · "+i.reason+" · "+i.key.join(" / ")+" · rows "+i.rows.join(", "))));
    if(r.excluded.length>100)$("issuetable").append(elem("li","Showing the first 100. The Excel audit lists every warning."));
    $("export").disabled=false;chart();await ledger();
    const unpairedA=r.baseline.columns.length-Object.keys(r.mapping).length,unpairedB=r.current.columns.length-Object.keys(r.mapping).length;
    message("Comparison complete · "+Object.keys(r.mapping).length+" paired columns"+(unpairedA||unpairedB?" · Unmapped columns: "+unpairedA+" baseline, "+unpairedB+" current":""));
  }catch(err){if(rev===state.revision)message(err.message,true);}finally{if(rev===state.revision)planSummary();}
};
function chart(){
  const r=state.result;if(!r)return;
  const metric=$("metric").value,base="/api/results/"+r.id+"/",query=metric?"?metric="+encodeURIComponent(metric):"";
  $("csv").href=base+"diff_detail.csv";$("xlsx").href=base+"diff_audit.xlsx";$("xlsx").hidden=!state.excel;
  $("htmlreport").href=base+"audit_report.html"+query;
  for(const id of ["csv","xlsx","htmlreport"])$(id).download="";
  $("chart").hidden=!metric;$("chartfoot").hidden=!metric;$("chartempty").hidden=!!metric;
  if(metric){$("chart").src=base+"chart.svg"+query;const rank=r.rankings[metric];$("total").textContent="Absolute total · "+rank.total;
    $("excludedmetric").textContent=rank.excluded?rank.excluded+" changes have missing or nonnumeric measures. They are excluded from the denominator.":"";}
}
$("metric").onchange=chart;
$("export").onclick=()=>{$("exportmenu").hidden=!$("exportmenu").hidden;$("export").setAttribute("aria-expanded",String(!$("exportmenu").hidden));};
document.addEventListener("click",e=>{if(!e.target.closest(".exports")||e.target.closest("#exportmenu a")){$("exportmenu").hidden=true;$("export").setAttribute("aria-expanded","false");}});
async function ledger(){
  if(!state.result)return;
  const req=++state.pageRequest, out=await api("/api/results/"+state.result.id+"/rows?status="+state.status+"&offset="+state.offset);
  if(req!==state.pageRequest)return;
  for(const b of document.querySelectorAll("[data-status]"))b.setAttribute("aria-pressed",String(b.dataset.status===state.status));
  $("diffcount").textContent=out.total+" records";$("rowempty").hidden=!!out.total;$("rowempty").textContent="No differences in this selection.";
  $("rows").replaceChildren();
  for(const item of out.rows){
    const tr=elem("tr");tr.className=item.status;
    const st=elem("td"),tag=elem("span",item.status);tag.className="tag "+item.status;st.append(tag);
    const key=elem("td",item.key.join(" / "));key.append(elem("small",item.column));tr.append(st,key);
    for(const val of [item.old,item.new,item.delta,item.rate==null?null:item.rate+"%"])tr.append(elem("td",val==null?"—":val===""?"(blank)":val));
    $("rows").append(tr);
  }
  $("paging").hidden=out.total<=50;$("range").textContent=(state.offset+1)+"–"+(state.offset+out.rows.length)+" / "+out.total;
  $("prev").disabled=!state.offset;$("next").disabled=state.offset+out.rows.length>=out.total;
}
function refresh(){ledger().catch(e=>message(e.message,true));}
for(const b of document.querySelectorAll("[data-status]"))b.onclick=()=>{state.status=b.dataset.status;state.offset=0;refresh();};
$("prev").onclick=()=>{state.offset=Math.max(0,state.offset-50);refresh();};$("next").onclick=()=>{state.offset+=50;refresh();};
api("/api/session").then(s=>{state.key=s.key;state.excel=s.excel;}).catch(err=>message(err.message,true));
