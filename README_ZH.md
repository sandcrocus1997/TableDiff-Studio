# TableDiff Studio

对照两份表格，查出哪些行新增、消失或发生改动，并找出对指标差异贡献最大的键。浏览器通过本机回环地址访问，数据在自己的电脑处理。

[English README](README.md) · [MIT 许可证](LICENSE)

## 启动

需要 Python 3.10 或以上版本。在项目目录运行 `python -m tablediff_studio`，Windows 可双击 `Launch-TableDiff.cmd`。默认从 127.0.0.1 的 8765 端口开始，端口占用时自动顺延。传 `--no-browser` 仅启动服务，传 `--port 0` 让系统分配端口，传 `--dry-check` 检查可用格式。结束终端进程即可关闭工作室。

安装命令入口可运行 `python -m pip install .`，之后直接执行 `tablediff-studio`。CSV、TSV 仅需标准库。使用 Excel 时安装可选依赖 `python -m pip install ".[excel]"`；离线机器可通过本地 wheel 安装。

## 从演示到自己的表

1. 点击 **Load demo pair** 载入原创的社区花园预算，也可分别拖入基期、当期文件。文本支持 UTF-8、UTF-8 BOM、GBK 和逗号、制表符；首行为表头。Excel 可分别选择工作表。
2. 在 **Column mapping** 中校对建议的主键与数值列。允许组合主键、忽略字段，也可将两张表中名称不同的列配成一对。
3. 点击 **Compare tables**。四张卡按行计数；差异明细按字段展开。可筛选全部、修改、新增、删除，图表可切换指标。没有配对的列会显示数量提示。
4. **Export audit** 可下载完整明细 CSV、带颜色批注和异常键清单的 Excel、或可打印的单页 HTML。HTML 内嵌贡献图、基期和当期文件 SHA-256、核对时间。打印选 A4。

## 核对口径

主键保留前导零、空格和大小写；任一主键分量为空，该行排除。某键在任一侧重复，两侧对应记录都排除，告警列出来源行号。不会把重复键误报为新增或删除。

仅所选指标列按十进制数比较，其余列按原文。差额为当期减基期，绝对差是其大小，变动率为差额除以基期绝对值再乘 100。基期为零、新增／删除或操作数缺失时，变动率留空。新增／删除按与结构性零的变化计入贡献；实际单元格缺值不会补零。每个指标独立按全部有效差额绝对值之和计算份额，再截取 Top-N。图表说明列出无法量化的变化数。

每份输入最多 8 MiB、20,000 个数据行、100 列、含表头 200,000 个单元格。表头不可重复或为空。常规十进制数和标准千分位可直接比较；保留为文本的格式化百分比、科学记数法等需先规范为数值。Excel 日期按 ISO 表示，公式按原文比较。Excel 导出保留文本类型；CSV 对疑似公式的文本添加前导单引号。

## 隐私与验证

服务只绑定 127.0.0.1，页面无外链。最多缓存四次结果，保存在内存中；超过 30 分钟后不可访问，下次访问时清理。关闭服务后释放。浏览器负责下载，工具不会改写输入。推荐在个人可信设备使用。

运行 `python -B -m unittest discover -s tests -v` 做离线回归。Excel 测试需要可选依赖。Windows PowerShell 5.1 使用 `tests/Test-Entrypoints.ps1` 验证启动器，已安装 Edge 和 Node 22+ 时可运行 `node tests/browser-smoke.mjs <截图.png>`。

## 批量对账

每份工作簿载入后即可单独选择工作表。以下命令将差异明细、可打印报告、摘要以及可选的 Excel 审计表写入新目录或空目录。开启 `--fail-on-diff` 后，存在增删改时仍生成报告并返回 2。重复键和空键另见 `summary.json` 的 excluded。

```sh
python -m tablediff_studio diff baseline.csv current.csv --keys id --metrics amount --out audit --fail-on-diff
python -m tablediff_studio diff budget.xlsx actual.xlsx --baseline-sheet Plan --current-sheet Actual --keys id --metrics amount --out audit-excel
```

![TableDiff Studio](docs/studio.png)
