# MindReport 2.0 & CrossReport 使用手册与数据库调用指南

本文档详细说明了 MindReport 2.0 报表系统在 Windows / Linux 下的使用方式，包括 **独立可执行程序 (`MindReport.exe`)** 的使用说明、连接不同类型数据库的配置格式与端到端调用示例。

---

## 一、Windows 独立可执行程序 (`MindReport.exe`) 使用说明

### 1.1 程序概述
`dist\MindReport.exe` 是通过 Nuitka 编译构建的 **Windows x64 独立单文件可执行程序**，具备以下工业级特性：
* **零环境依赖**：运行目标机**无需安装 Python、pip 或任何 Python 第三方库**。
* **内置高性能 C# 引擎**：已内嵌 .NET 8 单文件数据引擎 `CrossReportRunner.exe`，自动实现异构数据库连接、毫秒级时序规整降采样与紧凑流式传输。
* **智能多级 PDF 路由**：按优先级 **`Office (Word/WPS) > LibreOffice > Chrome/Edge`** 自动检测与导出。在未安装任何 Office 的工控机或服务器上，能直接调用 Chrome / Edge 无头浏览器输出高清矢量 PDF。

### 1.2 命令行参数说明

```text
MindReport.exe [-h] [-p PRJPATH] -d DOCXTPL -s DSDEF [-a DSPARA] [-r VPARA] [-f PDFPATH]
```

| 参数 | 全称 | 必填 | 说明 |
| :--- | :--- | :---: | :--- |
| **`-d`** | `--docxtpl` | **是** | 待渲染的 Word Jinja 模板文件路径（`.docx`） |
| **`-s`** | `--dsdef` | **是** | 数据集定义 XML 文件路径（`.dsdef`） |
| **`-a`** | `--dspara` | 否 | 数据库连接参数字符串（格式详见第二章节） |
| **`-r`** | `--vpara` | 否 | 运行时变量宏替换参数（格式如 `BatchNo=batch_001`） |
| **`-f`** | `--pdfpath` | 否 | 导出的 PDF 文件路径（可选，未指定时仅生成 `*_autogen.docx`） |
| **`-p`** | `--prjpath` | 否 | 项目根目录路径（可选，用于相对路径定位） |

---

## 二、数据库连接参数格式规范 (`-a` / `--dspara`)

通过命令行参数 `-a`（或 `--dspara`）传入数据库连接字符串。多个属性之间使用分号 `;` 分隔，键值对使用等号 `=` 连接：

```text
DSName=<数据源名>;DBType=<类型>;ServerName=<主机>;Port=<端口>;DBName=<库名>;User=<用户>;Password=<密码>;DBPath=<文件路径>
```

> [!IMPORTANT]
> **数据源名称匹配 (`DSName`)**：
> `DSName` 的值必须与报表定义文件（`.dsdef`）中各 `<Table>` 节点的 `<DataSource>` 标签内容严格一致。例如在 `LYO.dsdef` 中数据源为 `LYO1`，则连接参数必须包含 `DSName=LYO1`。

### 2.1 支持的参数键（大小写不敏感）

| 参数键名 | 别名支持 | 必填项 | 说明与默认值 |
| :--- | :--- | :---: | :--- |
| `DSName` | - | **是** | 数据源名称，需与 `.dsdef` 中的 `<DataSource>` 一致 |
| `DBType` | - | **是** | 数据库类型枚举值（数字 `0~6` 或字符串别名） |
| `ServerName` | `Host` | 视库而定 | 数据库服务器 IP 或域名（默认 `127.0.0.1`） |
| `Port` | - | 否 | 数据库端口号（未提供时按各数据库标准默认端口） |
| `DBName` | - | 视库而定 | 目标数据库名（Oracle 对应 Service Name 或 SID） |
| `User` | `UserID` | 视库而定 | 数据库登录用户名 |
| `Password` | `PassWord` | 视库而定 | 数据库登录密码 |
| `DBPath` | `Path` | SQLite必填 | 数据库文件的本地路径（SQLite / Access 专用） |

### 2.2 数据库类型枚举对照表 (`DBType`)

| 数字代码 | 别名字符串 | 对应数据库驱动 | 默认端口 | 跨平台支持 |
| :---: | :--- | :--- | :---: | :---: |
| **`4`** | `Sqlite` | `Microsoft.Data.Sqlite` | - | Windows / Linux / macOS |
| **`1`** | `MSSqlServer` | `Microsoft.Data.SqlClient` | 1433 | Windows / Linux / macOS |
| **`5`** | `MySql` | `MySqlConnector` | 3306 | Windows / Linux / macOS |
| **`6`** | `PostgreSql` | `Npgsql` | 5432 | Windows / Linux / macOS |
| **`2`** | `Oracle` | `Oracle.ManagedDataAccess.Core` | 1521 | Windows / Linux / macOS |
| **`0`** | `MSAccess` | OleDb Driver | - | 仅限 Windows（依赖本地 OLEDB 驱动） |
| **`3`** | `OleDB` | OleDb Driver | - | 仅限 Windows |

---

## 三、各数据库完整调用示例

### 1. SQLite 数据库 (`DBType=4`)

#### 参数格式
```text
DSName=LYO1;DBType=4;DBPath=tests/data/lyo_test.db
```

#### 调用命令示例
- **使用单一可执行文件 `MindReport.exe`**：
  ```powershell
  .\dist\MindReport.exe `
    -d "assets/BatchManagerDemo/Report/LYO.docx" `
    -s "assets/BatchManagerDemo/Report/LYO.dsdef" `
    -a "DSName=LYO1;DBType=4;DBPath=tests/data/lyo_test.db" `
    -r "BatchNo=batch_001" `
    -f "output/LYO_Report.pdf"
  ```
- **使用 Python 源码运行**：
  ```powershell
  python src/MindReport/main.py `
    -d "assets/BatchManagerDemo/Report/LYO.docx" `
    -s "assets/BatchManagerDemo/Report/LYO.dsdef" `
    -a "DSName=LYO1;DBType=4;DBPath=tests/data/lyo_test.db" `
    -r "BatchNo=batch_001" `
    -f "output/LYO_Report.pdf"
  ```
- **C# CrossReportRunner 原生调用**：
  ```powershell
  bin\win-x64\CrossReportRunner.exe `
    -s "assets/BatchManagerDemo/Report/LYO.dsdef" `
    -a "DSName=LYO1;DBType=4;DBPath=tests/data/lyo_test.db" `
    -r "BatchNo=batch_001" `
    --export-json="output/lyo_out.json"
  ```

---

### 2. Microsoft SQL Server (`DBType=1`)

广泛用于工控 SCADA、InTouch、WinCC、Rockwell FactoryTalk。

#### 参数格式
```text
DSName=LYO1;DBType=1;ServerName=192.168.1.100;Port=1433;DBName=BatchManagerDB;User=sa;Password=YourPassword123
```

#### 调用命令示例
- **使用 `MindReport.exe`**：
  ```powershell
  .\dist\MindReport.exe `
    -d "assets/BatchManagerDemo/Report/LYO.docx" `
    -s "assets/BatchManagerDemo/Report/LYO.dsdef" `
    -a "DSName=LYO1;DBType=1;ServerName=192.168.1.100;Port=1433;DBName=BatchManagerDB;User=sa;Password=YourPassword123" `
    -r "BatchNo=batch_001" `
    -f "output/LYO_SQLServer_Report.pdf"
  ```

> [!NOTE]
> `CrossReportRunner` 内部默认启用了 `TrustServerCertificate=True;Timeout=30;`，原生支持自签名证书连接。

---

### 3. MySQL / MariaDB (`DBType=5`)

适用于开源技术栈 MES、IoT 采集网关。

#### 参数格式
```text
DSName=LYO1;DBType=5;ServerName=192.168.1.120;Port=3306;DBName=batch_tracking;User=root;Password=MySqlRootPassword!
```

#### 调用命令示例
- **使用 `MindReport.exe`**：
  ```powershell
  .\dist\MindReport.exe `
    -d "assets/BatchManagerDemo/Report/LYO.docx" `
    -s "assets/BatchManagerDemo/Report/LYO.dsdef" `
    -a "DSName=LYO1;DBType=5;ServerName=192.168.1.120;Port=3306;DBName=batch_tracking;User=root;Password=MySqlRootPassword!" `
    -r "BatchNo=batch_001" `
    -f "output/LYO_MySQL_Report.pdf"
  ```

---

### 4. PostgreSQL (`DBType=6`)

适用于半导体、生物制药高端装备与时序扩展数据库（TimescaleDB）。

#### 参数格式
```text
DSName=LYO1;DBType=6;Host=192.168.1.130;Port=5432;DBName=mes_production;User=postgres;Password=PgSecurePass2026
```

#### 调用命令示例
- **使用 `MindReport.exe`**：
  ```powershell
  .\dist\MindReport.exe `
    -d "assets/BatchManagerDemo/Report/LYO.docx" `
    -s "assets/BatchManagerDemo/Report/LYO.dsdef" `
    -a "DSName=LYO1;DBType=6;Host=192.168.1.130;Port=5432;DBName=mes_production;User=postgres;Password=PgSecurePass2026" `
    -r "BatchNo=batch_001" `
    -f "output/LYO_Postgres_Report.pdf"
  ```

---

### 5. Oracle Database (`DBType=2`)

适用于集团级 MES、历史数据仓库中心。

#### 参数格式（`DBName` 对应 Service Name 或 SID，如 `ORCL`）
```text
DSName=LYO1;DBType=2;ServerName=192.168.1.150;Port=1521;DBName=ORCL;User=c##lyo_report;Password=OracleReportPass123
```

#### 调用命令示例
- **使用 `MindReport.exe`**：
  ```powershell
  .\dist\MindReport.exe `
    -d "assets/BatchManagerDemo/Report/LYO.docx" `
    -s "assets/BatchManagerDemo/Report/LYO.dsdef" `
    -a "DSName=LYO1;DBType=2;ServerName=192.168.1.150;Port=1521;DBName=ORCL;User=c##lyo_report;Password=OracleReportPass123" `
    -r "BatchNo=batch_001" `
    -f "output/LYO_Oracle_Report.pdf"
  ```

---

### 6. Microsoft Access / OLE DB (`DBType=0` / `DBType=3`)

用于兼容遗留老旧系统的 `.mdb` / `.accdb` 文件。

#### 参数格式
```text
DSName=LYO1;DBType=0;DBPath=C:\LegacyData\MachineData.mdb
```

---

## 四、运行时实用技巧与环境配置

### 4.1 临时目录与磁盘空间注意事项
`MindReport.exe` 作为 Onefile 封装文件，在启动时会将内核与必要资源自解压至 Windows 的临时目录 `%TEMP%`（解压体积极小，运行结束后自动清理）。
* **如果操作系统 C 盘可用空间极低（小于 200MB）**，可能会引发 `[Error 112] There is not enough space on the disk`。
* **解决办法**：在运行命令前，将临时目录重定向至空间充裕的磁盘即可：
  * **CMD**：
    ```cmd
    set TEMP=D:\tmp&& set TMP=D:\tmp&& dist\MindReport.exe -d ...
    ```
  * **PowerShell**：
    ```powershell
    $env:TEMP="D:\tmp"; $env:TMP="D:\tmp"; .\dist\MindReport.exe -d ...
    ```

### 4.2 运行时宏替换参数 (`-r` / `--vpara`)
用于向 `.dsdef` 中定义的 SQL 查询注入动态参数（如批次号、起止时间等）：
```powershell
# 单个变量
-r "BatchNo=batch_001"

# 多个变量（分号分隔）
-r "BatchNo=batch_001;LineNo=L01;StartTime=2026-10-01 00:00:00;EndTime=2026-10-02 00:00:00"
```
SQL 中通过 `[%变量名%]` 引用：
```sql
SELECT * FROM LYO1_LYO_Header WHERE BatchNo = '[%BatchNo%]' AND LineNo = '[%LineNo%]'
```

> [!IMPORTANT]
> **图表开关变量 `linechart`**：模板中的工艺曲线（Section6:History trend）被 Jinja 条件 `{% if Variables.linechart=="true" %}` 门控。若 `-r` 未传 `linechart=true`，渲染时整段图表会被移除（Word 与 PDF 都不含曲线）。需要曲线时务必附加该变量：
> ```powershell
> -r "BatchNo=batch_001;linechart=true"
> ```

### 4.3 仅生成数据 JSON 进行联调诊断
直接调用 `CrossReportRunner.exe` 进行 SQL 查询与时序规整验证：
```powershell
bin\win-x64\CrossReportRunner.exe `
  -s "assets/BatchManagerDemo/Report/LYO.dsdef" `
  -a "DSName=LYO1;DBType=4;DBPath=tests/data/lyo_test.db" `
  -r "BatchNo=batch_001" `
  --export-json="output/debug_data.json"
```

### 4.4 源码重新打包为 exe
如果修改了 Python 业务逻辑或模板解析规则，可在 Windows 开发机上运行预置脚本一键重新编译封包：
```powershell
.\scripts\build_nuitka.bat
```
输出的可执行文件将自动刷新到 [`dist\MindReport.exe`](file:///Z:/E/docxReport/dist/MindReport.exe)。

> [!NOTE]
> 打包脚本会自动检测本机 Visual Studio（vswhere 优先，回退常见版本）与最新 Windows SDK，并以本地磁盘对象缓存 + 并行编译支持增量重打包；无需手工指定 VS 路径或 SDK 版本。

---

## 五、端到端流程与组件

从设计文件到最终 PDF 的完整数据流：

```text
[设计阶段]  MES 报表设计器 → *.dsdef (XML 数据集定义)    Word/WPS → *.docx (Jinja2 模板)
                 │                                            │
[1 查询]  CrossReportRunner (.NET 8)   ← -s dsdef  -a dspara  -r vpara
    DsDefParser 解析 <Table>/<Sql>/<Sampling>/<Union>
    DbConnectionConfig + DbFactory 建立连接（5 类纯托管驱动）
    SqlParameterResolver 替换 [%BatchNo%] / [#ParentField#]
    执行 SQL → SamplingEngine 时序抽样 → UnionManager 合并 + 排序
    StreamSerializer：紧凑 JSON 经 GZip 写 stdout（零磁盘中转）
                 │  stdout gzip
[2 解压/建上下文]  RunnerLauncher 启动二进制 + gzip.decompress + json.loads → payload
    ContextBuilder：{Variables, 表名:[LazyRowProxy,…]}  ← Jinja2 上下文
                 │
[3 渲染]  DocxRenderer (docxtpl)
    ChartUpdater 先重写内嵌 Excel 与图表 c:cat/c:val 缓存
    jinja2.Environment(filters.datetimefmt) → tpl.render → *_autogen.docx
                 │
[4 转 PDF]  PdfRouter：Office/WPS COM > LibreOffice > Chrome(mammoth→HTML→headless) > Univer 兜底
                 ▼
               *.pdf
```

| 阶段 | 关键文件 | 产物 |
| :--- | :--- | :--- |
| 查询 | `src/CrossReportRunner/Program.cs`、`Parsers/DsDefParser.cs`、`Engine/*`、`Serialization/StreamSerializer.cs` | stdout Gzip JSON |
| 调度/解压 | `src/MindReport/runner_launcher.py` | payload dict |
| 上下文 | `src/MindReport/context_builder.py` | Jinja2 context |
| 渲染 + 图表 | `src/MindReport/docx_renderer.py`、`chart_updater.py` | `*_autogen.docx` |
| PDF | `src/MindReport/pdf_router.py` | `*.pdf` |
| 主入口 | `src/MindReport/main.py`（`run_report_pipeline`） | 退出码 |

**管道 payload 结构**（`CrossReportRunner` 输出、`RunnerLauncher` 解压后）：

```json
{
  "Tables": {
    "LYO1_LYO_ProcessValue": {
      "Columns": ["RecordTime", "TE201", "..."],
      "Rows": [["2026-10-17 08:00:00", -45.0, "..."]]
    }
  },
  "Variables": { "BatchNo": "batch_001" }
}
```

---

## 六、程序化调用方式（供其他工具集成）

除第一/三章的命令行用法外，还可通过以下方式把本管线嵌入其他程序。

### 6.1 Python API（直接调用主入口）

```python
from pathlib import Path
from src.MindReport.main import run_report_pipeline

code = run_report_pipeline(
    base_dir=Path("."),                       # 项目根目录（用于定位 runner 二进制）
    docxtpl="LYO.docx",                       # Word Jinja2 模板
    dsdef="LYO.dsdef",                        # 数据集定义
    dspara="DSName=LYO1;DBType=4;DBPath=lyo.db",
    vpara="BatchNo=batch_001",
    pdfpath="out/LYO.pdf",                    # 可选；为空则只产 *_autogen.docx
)
# code: 0 成功 / 1 管线异常 / 2 无可用 PDF 引擎
```

### 6.2 仅用 C# 数据引擎 + 管道协议（自定义渲染端）

`CrossReportRunner` 可独立运行，通过 stdout 输出 Gzip 压缩的紧凑 JSON，供任意语言的渲染端消费：

```powershell
bin\win-x64\CrossReportRunner.exe `
  -s "LYO.dsdef" -a "DSName=LYO1;DBType=4;DBPath=lyo.db" -r "BatchNo=batch_001" `
  --output-mode=pipe-gzip
```

Python 消费示例：

```python
import subprocess, gzip, json

cmd = [runner_exe, "--dsdef=LYO.dsdef", "--dspara=DSName=LYO1;DBType=4;DBPath=lyo.db",
       "--vpara=BatchNo=batch_001", "--output-mode=pipe-gzip"]
p = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
out, err = p.communicate()
if p.returncode != 0:
    raise RuntimeError(err.decode("utf-8", "ignore"))
payload = json.loads(gzip.decompress(out))   # 喂给自己的渲染器
```

* `--output-mode=pipe-gzip`（默认）：Gzip JSON 直接写 stdout，零磁盘 I/O。
* `--export-json=PATH`：额外落盘一份 JSON，便于离线排查（见 4.3）。
* 参数别名：`-s/--dsdef`、`-a/--dspara`、`-r/--vpara`。

### 6.3 仅做 DOCX → PDF 转换（已有 Word 文件）

```python
from src.MindReport.pdf_router import PdfRouter

ok = PdfRouter.convert_docx_to_pdf(
    "LYO_autogen.docx", "LYO.pdf",
    force_engine="auto",   # auto / office / libreoffice / chrome / univer
)
engine = PdfRouter.detect_engine()   # 返回当前可用引擎名或 None
```

### 6.4 退出码规范

| 程序 | 码 | 含义 |
| :--- | :---: | :--- |
| MindReport | `0` | 成功生成 Word（及 PDF，若指定 `-f`） |
| MindReport | `1` | 管线异常（查询/渲染失败等） |
| MindReport | `2` | 无可用 PDF 引擎；`*_autogen.docx` 仍完整保留 |
| CrossReportRunner | `0` | 查询成功 |
| CrossReportRunner | `2` | `.dsdef` 文件不存在或非法 |
| CrossReportRunner | `4` | 数据库连接/SQL 执行/抽样异常 |

### 6.5 图表更新与 PDF 保真注意事项

* `ChartUpdater` 会用抽样后的时序数据重写 Word 内嵌 Excel 数据点与图表 `c:cat`/`c:val` 缓存，并按内联形状 `descr` 中的 `segment=N` 设置主刻度间隔；分类轴直接使用真实 `RecordTime`，不改动轴样式与序列配色。
* **Chrome/Edge 兜底**经 `mammoth → HTML → headless` 导出，**PDF 中不会包含 Word 内嵌图表**；如需工艺曲线在 PDF 中保真，请走 **Office/WPS COM** 或 **LibreOffice** 路径（安装其中之一即可被自动优先选用）。

---

## 七、图表报表示例与配置

本章以 `LYO` 冻干报表为例，说明含图表的模板、图表内部配置、生成产物与 PDF 保真前提。

### 7.1 含图表的 docx 清单

| 文件 | 说明 | 图表分类点数 |
| :--- | :--- | :---: |
| `assets/BatchManagerDemo/Report/LYO.docx` | **原始模板**：2 个图表，分类轴为占位数据（"time 1..4"） | 4（占位） |
| `assets/BatchManagerDemo/Report/LYO1.docx` | 模板变体：轴 ID 不同，图表结构相同 | 4 |
| `assets/BatchManagerDemo/Report/LYO_autogen.docx` | **管线生成产物**：图表已用真实抽样数据重写 | 15（真实） |
| `tests/data/lyo_chart_template.docx` | 测试夹具（`LYO.docx` 副本，已纳入版本控制） | 4 |

### 7.2 图表内部配置

**chart1.xml — 真空 + 搁板/产品温度（双值轴）**
* 4 条序列：`VacuumSetpoint`（左值轴 `ubar`）、`ShelfTemp` / `TE201` / `TE202`（右值轴 `℃`）
* 轴：`dateAx`（标题 `Data/Time(YYYY-M-D HH:MM:SS)`）+ 左 `valAx(ubar)` + 右 `valAx(℃)` + 隐藏 `catAx`（`delete=1`）
* 内嵌工作簿：`word/embeddings/Microsoft_Excel_Worksheet1.xlsx`

**chart2.xml — 产品温度探针**
* 10 条序列：`TE101` … `TE110`
* 轴：`dateAx` + 单 `valAx(℃)`
* 内嵌工作簿：`word/embeddings/Microsoft_Excel_Worksheet2.xlsx`

**两图共同配置**
* 内联形状 `descr="segment=10"`：主刻度间隔来源。`ChartUpdater` 按 `interval=ceil(点数/segment)` 在非刻度位置置空分类标签（末点恒保留），15 点时段刻度落在 idx `{0,2,4,6,8,10,12,14}`。
* 分类轴公式：模板 `Sheet1!$A$2:$A$5`（4 点）→ 生成后 `Sheet1!$A$2:$A$16`（15 点真实 `RecordTime`）。
* 序列名编码为 `LYO1_LYO_ProcessValue.<列名>`，与内嵌 Excel 第一行表头一致，`ChartUpdater` 据此把 payload 列绑定到对应序列。
* `c:externalData/autoUpdate=0`：Word 直接按缓存渲染，因此重写 `c:cat`（`strCache`）与 `c:val`（`numCache`）即可更新曲线；轴样式、序列配色、marker/smooth 均不改动。

### 7.3 导出的 PDF 清单

| 文件 | 来源 | 是否含图表 |
| :--- | :--- | :---: |
| `assets/BatchManagerDemo/Report/LYO.pdf` | 2019 原设计器导出（参考样张，535KB） | **含完整工艺曲线** |
| `output/LYO_flow_demo.pdf` | 源码全链路演示 | 否（Chrome 兜底） |
| `output/LYO_exe_check.pdf` | 打包 exe 验证 | 否（Chrome 兜底） |
| `output/LYO_chart_check.pdf` | ChartUpdater 源码验证 | 否（Chrome 兜底） |
| `output/LYO_Report.pdf` / `LYO_Nuitka_Report.pdf` | 历史运行 | 否 |

### 7.4 PDF 保真前提

> [!IMPORTANT]
> 图表数据虽已正确写入 `*_autogen.docx`，但 **Chrome/Edge 兜底路径（mammoth→HTML）不会把 Word 内嵌图表渲染进 PDF**。要在 PDF 中看到工艺曲线，运行机器须安装 **Word/WPS** 或 **LibreOffice**（`PdfRouter` 会按 `Office > LibreOffice > Chrome` 自动优先选用）。仅含 Chrome 的机器只能得到不含图表的 PDF，此时 Word 产物仍完整保真。

### 7.5 验证图表是否已更新

检查生成的 `*_autogen.docx`（本质是 zip）内图表缓存即可：

```python
import zipfile
from lxml import etree
NS = {'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart'}
z = zipfile.ZipFile('assets/BatchManagerDemo/Report/LYO_autogen.docx')
t = etree.fromstring(z.read('word/charts/chart1.xml'))
ser = t.xpath('.//c:plotArea/c:lineChart/c:ser', namespaces=NS)[0]
cat = ser.find('c:cat/c:strRef', NS)
print(cat.find('c:f', NS).text)                                  # Sheet1!$A$2:$A$16
print(cat.find('c:strCache/c:ptCount', NS).get('val'))           # 15
print(cat.findall('c:strCache/c:pt', NS)[0].find('c:v', NS).text)  # 2026-10-17 08:00:00
```

`ptCount` 等于抽样后的值行数、`c:f` 范围扩展到 `$N+1`、首标签为真实 `RecordTime`，即表明图表已随批次数据更新。

### 7.6 启用图表的完整调用示例

曲线受 `Variables.linechart` 门控（见 4.2），且 PDF 保真需 Office/LibreOffice（见 7.4）。含曲线的完整调用：

```powershell
.\dist\MindReport.exe `
  -d "assets/BatchManagerDemo/Report/LYO.docx" `
  -s "assets/BatchManagerDemo/Report/LYO.dsdef" `
  -a "DSName=LYO1;DBType=4;DBPath=tests/data/lyo_test.db" `
  -r "BatchNo=batch_001;linechart=true" `
  -f "output/LYO_lo_chart.pdf"
```

* 缺少 `linechart=true` → 产物只有表格、无 Section6 曲线。
* 仅有 Chrome/Edge 时 PDF 不含曲线；安装 LibreOffice（或 Word/WPS）后自动优先选用，PDF 才含工艺曲线。
* 参考产物：`output/LYO_lo_chart.pdf`（LibreOffice 渲染，7 页，含 6-1 AFD-1 与 6-2 ProductTemp 两图，横轴为真实批次 RecordTime）。

---

## 八、真实 SQL Server 端到端验证与 pipe-gzip/TLS 注意事项

### 8.1 真库端到端验证结果（2026-12-20）

环境：SQL Server `192.167.200.13:1433`，库 `batch_20190828-003`（批次 `batch_20190828-003`，2019-08-28 10:41:03 起）；
模板/定义 `assets/BatchManagerDemo/Report/LYO.docx` / `LYO.dsdef`；`-r "BatchNo=batch_20190828-003;linechart=true"`；LibreOffice 导出。
本地 exe 与 v1.1.3 CI 在线编译 exe 均复验通过。

| 项 | 结果 |
| :--- | :--- |
| 连通 / schema | OK，LYO1 各表齐全 |
| 抽样 + Union | Header 1 / Parameter 4 / Alarm 24 / ProcessValue 3（25 raw → 2 值 + 1 日志）/ ProcessLog 1 |
| 管线退出码 | 0 |
| 图表 | `drawings=2`；PDF 6 页 6 图，横轴真实 RecordTime（10:41:05 → 10:42:05） |
| null 渲染 | 值行真实数值（26/21/38/…），日志行走 message 分支，无 "None" |
| 产物 | `output/LYO_sqlserver.pdf`、`output/LYO_ci113.pdf` |

### 8.2 pipe-gzip 与 TLS 警告注意事项

* Microsoft.Data.SqlClient 协商到 TLS 1.0/1.1 时会打印“安全警告”。**历史版本该警告写到 stdout**，会污染
  `--output-mode=pipe-gzip` 的 gzip 流，使消费端报 `Not a gzipped file`。
* 自 v1.1.3 起 runner 在 pipe-gzip 模式将 `Console.Out` 重定向到 stderr，stdout 仅承载 gzip payload，警告改见 stderr。
* 自行集成 runner 管道时：**只读 stdout 做 gzip 解压，stderr 仅作诊断**；不要 `2>&1` 合并后再解压。
* 生产建议 SQL Server 启用 TLS 1.2+ 以消除警告；连接串默认 `TrustServerCertificate=True` 支持自签名证书。

### 8.3 一键复验脚本

`scripts/runMindReportTest.bat` 串联实际测试流程：连通/schema 探针 → 批次/raw 规模探针 → `LYO.dsdef` 抽样+Union 导出 →
全管线（`linechart=true` + LibreOffice）→ 图表/PDF/数值自动核对。
密码经环境变量 `MR_DB_PSW` 或交互输入，**不写入脚本/仓库**。
默认 **pipe-gzip 零磁盘**：查询结果经 stdout gzip 流式消费（`scripts/mrtest_consume.py`），不落地；
设 `MR_DUMP_JSON=1` 切换调试态，明文 JSON 落盘到 `.tmp\mrtest\*.json`。
`MR_DSPARA` / `MR_BATCH_NO` / `MR_DSDEF` 可覆盖连接/批次/定义，便于大数据量对照测试。
200,000 行对照实测：pipe-gzip **7.6s / 0 字节落盘** vs 明文落盘 **15.2s / 78MB**（约 2× 提速、零磁盘 I/O）。
