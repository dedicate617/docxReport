@echo off
setlocal enabledelayedexpansion
rem =====================================================================
rem  runMindReportTest.bat - 真实 SQL Server LYO 报表一键复验脚本
rem  串联实际测试流程：
rem    [1] 连通性 / schema 探针
rem    [2] 批次号 / raw 时序规模探针
rem    [3] LYO.dsdef 抽样 + Union 导出
rem    [4] 全管线渲染 + LibreOffice 导出 PDF (linechart=true)
rem    [5] 图表 / PDF / 数值自动核对
rem  模式开关：
rem    MR_DUMP_JSON=1  调试态：查询结果明文 JSON 落盘 (.tmp\mrtest\*.json)
rem    默认(未设)      pipe-gzip 零磁盘：结果经 stdout gzip 流式消费，不落地
rem  覆盖参数（便于大数据量对照测试）：MR_DSPARA / MR_BATCH_NO / MR_DSDEF
rem  密码经环境变量 MR_DB_PSW 或交互输入，不写入脚本/仓库。
rem  注意：pipe-gzip 的 stdout 仅承载 gzip；SqlClient TLS 警告见 stderr，
rem        集成时不要 2>&1 合并后再解压（详见 manual.md 8.2）。
rem =====================================================================

set "REPO=%~dp0.."
cd /d "%REPO%"

rem ---- 可配置参数 ----
set "DB_HOST=192.167.200.13"
set "DB_PORT=1433"
set "DB_USER=sa"
set "DB_NAME=batch_20190828-003"
set "BATCH_NO=batch_20190828-003"
set "LO_DIR=Z:\E\LibreOffice\program"
set "RUNNER=bin\win-x64\CrossReportRunner.exe"
set "MINDREPORT=dist\MindReport.exe"
set "DSDEF=assets\BatchManagerDemo\Report\LYO.dsdef"
set "DOCX=assets\BatchManagerDemo\Report\LYO.docx"
set "OUT=output"
set "T=%REPO%\.tmp\mrtest"

rem ---- 连接串：MR_DSPARA 覆盖优先，否则交互/环境变量密码 ----
if "%MR_DSPARA%"=="" (
    if "%MR_DB_PSW%"=="" set /p MR_DB_PSW="SQL Server password for %DB_USER%@%DB_HOST%: "
    set "DSPARA=DSName=LYO1;DBType=1;ServerName=%DB_HOST%;Port=%DB_PORT%;DBName=%DB_NAME%;User=%DB_USER%;Password=!MR_DB_PSW!"
) else (
    set "DSPARA=%MR_DSPARA%"
)
if not "%MR_BATCH_NO%"=="" set "BATCH_NO=%MR_BATCH_NO%"
if not "%MR_DSDEF%"=="" set "DSDEF=%MR_DSDEF%"

rem LibreOffice 加入 PATH 末尾（追加而非前置，避免其 DLL 遮蔽 Python 依赖）
set "PATH=%PATH%;%LO_DIR%"
if not exist "%T%" mkdir "%T%"
if not exist "%OUT%" mkdir "%OUT%"
if not exist "%RUNNER%" (
    echo [ERROR] runner missing: %RUNNER%  -- run build.ps1 / dotnet publish first
    exit /b 1
)

rem ---- [1] 连通性 / schema 探针 ----
echo [1] probe connectivity / schema
python -c "open(r'%T%\probe.dsdef','w').write('<Report><Tables><Table><Name>tbl_probe</Name><DataSource>LYO1</DataSource><Sql>SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES ORDER BY TABLE_NAME</Sql><EnableSampling>False</EnableSampling></Table></Tables></Report>')"
if "%MR_DUMP_JSON%"=="1" (
    "%RUNNER%" -s "%T%\probe.dsdef" -a "%DSPARA%" --output-mode=file --export-json="%T%\tables.json"
    if errorlevel 1 ( echo [FAIL] step1 connectivity & exit /b 1 )
    python scripts\mrtest_consume.py tables "%T%\tables.json"
) else (
    "%RUNNER%" -s "%T%\probe.dsdef" -a "%DSPARA%" --output-mode=pipe-gzip | python scripts\mrtest_consume.py tables
    if errorlevel 1 ( echo [FAIL] step1 connectivity & exit /b 1 )
)

rem ---- [2] 批次号 / raw 规模探针 ----
echo [2] probe batch / raw stats
python -c "open(r'%T%\probe2.dsdef','w').write('<Report><Tables><Table><Name>hdr</Name><DataSource>LYO1</DataSource><Sql>SELECT BatchNo,StartTime,EndTime FROM LYO1_LYO_Header</Sql><EnableSampling>False</EnableSampling></Table><Table><Name>pv_stats</Name><DataSource>LYO1</DataSource><Sql>SELECT COUNT(*) AS n, MIN(RecordTime) AS tmin, MAX(RecordTime) AS tmax FROM LYO1_LYO_ProcessValue</Sql><EnableSampling>False</EnableSampling></Table></Tables></Report>')"
if "%MR_DUMP_JSON%"=="1" (
    "%RUNNER%" -s "%T%\probe2.dsdef" -a "%DSPARA%" --output-mode=file --export-json="%T%\probe2.json"
    if errorlevel 1 ( echo [FAIL] step2 probe & exit /b 1 )
    python scripts\mrtest_consume.py probe2 "%T%\probe2.json"
) else (
    "%RUNNER%" -s "%T%\probe2.dsdef" -a "%DSPARA%" --output-mode=pipe-gzip | python scripts\mrtest_consume.py probe2
    if errorlevel 1 ( echo [FAIL] step2 probe & exit /b 1 )
)

rem ---- [3] LYO.dsdef 抽样 + Union（默认零磁盘；MR_DUMP_JSON=1 落盘调试） ----
echo [3] sample + union via dsdef
if "%MR_DUMP_JSON%"=="1" (
    "%RUNNER%" -s "%DSDEF%" -a "%DSPARA%" -r "BatchNo=%BATCH_NO%" --output-mode=file --export-json="%T%\real_out.json"
    if errorlevel 1 ( echo [FAIL] step3 sampling & exit /b 1 )
    python scripts\mrtest_consume.py real "%T%\real_out.json"
) else (
    "%RUNNER%" -s "%DSDEF%" -a "%DSPARA%" -r "BatchNo=%BATCH_NO%" --output-mode=pipe-gzip | python scripts\mrtest_consume.py real
    if errorlevel 1 ( echo [FAIL] step3 sampling & exit /b 1 )
)

rem ---- [4] 全管线渲染 + PDF (linechart=true) ----
rem 默认走源码管线（始终含最新修复，runner 取 bin\win-x64，内部 pipe-gzip 零磁盘）；
rem 设 MR_USE_EXE=1 改用 dist\MindReport.exe（须先重新打包，否则可能为旧版）。
echo [4] full pipeline + LibreOffice PDF
if "%MR_USE_EXE%"=="1" (
    "%MINDREPORT%" -d "%DOCX%" -s "%DSDEF%" -a "%DSPARA%" -r "BatchNo=%BATCH_NO%;linechart=true" -f "%OUT%\LYO_test.pdf"
) else (
    python src\MindReport\main.py -d "%DOCX%" -s "%DSDEF%" -a "%DSPARA%" -r "BatchNo=%BATCH_NO%;linechart=true" -f "%OUT%\LYO_test.pdf"
)
if errorlevel 1 ( echo [FAIL] step4 pipeline & exit /b 1 )

rem ---- [5] 自动核对：图表 drawing / PDF 页与图 / 值行数值非 None ----
echo [5] verify charts / pdf / numeric rendering
python -c "import zipfile;print('DRAWINGS:',zipfile.ZipFile(r'%DOCX%'.replace('.docx','_autogen.docx')).read('word/document.xml').decode('utf-8').count('<w:drawing>'))"
python -c "import fitz;d=fitz.open(r'%OUT%\LYO_test.pdf');print('PDF_PAGES:',d.page_count,'IMAGES:',sum(len(p.get_images()) for p in d))"
python -c "from docx import Document;t=Document(r'%DOCX%'.replace('.docx','_autogen.docx')).tables[5];rows=[[c.text.strip() for c in r.cells] for r in t.rows];val=[r for r in rows if r and r[0][:4]=='2019' and r[1].replace('.','',1).replace('-','',1).isdigit()];print('VALUE_ROW_SAMPLE:',val[0][:6] if val else 'NONE');print('NULL_RENDER_OK:',bool(val) and all('None' not in r[1:6] for r in val))"

echo [DONE] artifacts: %OUT%\LYO_test.pdf
endlocal