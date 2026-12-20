# 遗留项跟进计划（2026-12-14）

对照 `docs/superpowers/specs/2026-10-17-cross-platform-reportrunner-design.md` 与 SDD 账本（10 任务 DONE），
梳理本轮 ChartUpdater / LO / CI 工作之后仍未完成的项目，并按优先级实施。

优先级顺序：P0 = C9 + D11；P1 = A1/A2/A4 + C10；P2 = B7（CI 可验证部分）；受阻 = A3 / B5 / B6 / B8 / D12（需外部资源或决策）。

## P0 — 立即实施
- [x] **C9 Section3 参数表数值列渲染为 "None"**
  - 根因：Union 给所有行追加 `Message` 列（值行为 None）。模板用 `{% if r.Message is defined %}` 判断日志行；
    `LazyRowProxy` 对 None 仍返回属性 → `is defined` 为真 → 值行误入 Message 分支（colspan + None），数值分支被跳过。
  - 修复：`LazyRowProxy.__getattr__` 对映射值为 None 时抛 `AttributeError`（Jinja 视为 undefined）：
    值行 `Message is defined` 为假 → 走数值分支；空值渲染为空白而非 "None"。
  - 回归测试：值行/日志行分支选择 + None 渲染空白。
- [x] **D11 推送本地 commit 到 origin/main**（含本轮新 fix）。

## P1 — 规范落地
- [x] **A1 §6.2 日志审计与脱敏**：统一 `md.log`（保留 stderr）；对 `--dspara` 的 `Password`/`User` 等敏感字段脱敏后再记录。
- [x] **A2 §6.1 退出码 0–6**：main 细分 1(参数)/2(dsdef)/5(渲染)/6(PDF 双引擎失败)；runner 细分 2(dsdef)/3(连接)/4(SQL/抽样)。
- [x] **A4 requirements.txt 补依赖**：`mammoth`（Chrome 兜底）、`pywin32`（Office COM，仅 Windows）。
- [x] **C10 LO 隔离自动化回归测试**：mock subprocess 验证独立 UserInstallation、锁串行、重试与 %PDF 校验。

## P2 — CI 可验证的跨平台项（本轮评估后转为受阻）
- [x] **B7 干净 Linux 免 .NET 运行**：已在 ARM32 真机(Raspbian 10 buster, armv7l, 192.167.100.188)验证——PATH 无 dotnet、DOTNET_ROOT unset、ldconfig 无 coreclr、~/.dotnet 仅 sentinel/缓存(无 dotnet 二进制/shared/host)；直接执行 /mnt/sdx/dev/docxReport/CrossReportRunner(linux-arm 自包含) RC=0、抽样 834 行，免安装达标。

## 受阻 / 需外部资源或决策（本环境无法完成，记录待办）
- [ ] **A3 Univer 真实无头适配器**：现为占位 stub（exit 10）。需 Univer Exchange 服务/授权，外部依赖，暂保留降级链。
- [x] **B5 降级验证 PASS**：参考行灌 SQLite + EnableSampling=False，6 表列集合对齐 LYO.xml schema、行/字段与 LYO.json 0 差异（null≡缺失，含 Union 3+4=7）。**完整 B5（抽样复算一致）仍需原始 raw 生产库**：已枚举 192.167.200.13 全部 36 库（LYO1_LYO_ProcessValue / LYO1_ProcessValue / Header 窗），无 2019-08-12~13 时间窗（batch_001 库为 2019-07-01；其余 08-08/08-15/08-27/08-28），参考 raw 不在本实例，待持有参考批次的服务器/库。
- [x] **B6 已在 ARM32 真机(192.167.100.188, /mnt/sdx/dev/docxReport)实测**：零磁盘 I/O 达标(new_files=[])；50k 行抽样 834 行峰值 93.07MB、1 行基线 90.29MB → **>80MB 未达标**，下限为自包含单文件运行时/bundle 映射；流式采样已使内存不随 raw 行数增长(50k 仅 +3MB)。用户决策：**接受现状并修订规范**——§7.2 已修订为 ARM32 自包含单文件 ≤100MB（实测 93.07MB 达标），≤80MB 仅适用裁剪/框架依赖形态。ARM64(192.167.8.190, /home/m/work/docxReport, Debian 12 aarch64) 复测：零 IO 达标、50k 行 110.64MB、1 行基线 105.39MB；§7.2 按架构修订 ARM32≤100MB / ARM64≤120MB，均达标。B6 关闭。
- [x] **B8 SQL Server 真库端到端 PASS**：192.167.200.13:1433/batch_20190828-003，LYO.dsdef 抽样+Union+渲染+LibreOffice PDF（6 页含真实批次曲线 batch_20190828-003）。修复 pipe-gzip 被 SqlClient TLS 警告污染（Console.Out→stderr）。MySQL/Pg/Oracle 仍待实例。
- [x] **D12 未跟踪文件**：用户决策采用 **ignore**；已加入 .gitignore（/MindReport.py、/mindreport_readme.txt、/assets/）。

## 实施记录
- C9=b605a5e；A1/A2/A4/C10=a063847；D11 推送 c337e64..a063847。Python 30 passed、.NET 7 passed。

## 验证
- 每步跑对应 pytest；C9 用含 if/else 分支的模板回归；A1/A2 用单元/集成断言；B7 由 CI container job 验证。
- 完成后统一推送 origin/main（触发 CI）。