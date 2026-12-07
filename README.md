# 水务数仓 · 月报口径复算（XLSX 模板 → SQLite 复算脚本）

数仓按月报口径复算时，先判断每个合计项能不能出数：网页上传**一份月报 XLSX 模板**和
**本期事实 CSV**，把 CSV 装入 SQLite 的 `facts(plant, month, metric, value)` 表；
沿用既有「合计编号 + 单矩形 SUM」读法，把模板每个合计项引用矩形展开成预期明细键，
编成一份**内嵌全部预期键、可下载、可脱离网页和工作簿重跑**的 SQL 脚本；网页直接运行
这份脚本，逐项返回**合计值、缺报键数、重键数**。

口径要点（与需求逐条对应）：

- `value` 为空也算已报（CSV 空值装载为 SQL `NULL`，按“行是否存在”判定已报）；
- 齐报、无重键、值全为空时，合计为 **0**（`COALESCE(SUM(...),0)`）；
- 某合计项缺报或被重键污染时，**只有该项合计值留空（NULL）**，其余项照常出数；
- 模板出现**公式无法识别、引用越界、引用键不唯一**（另含合计编号重复）时，
  逐条指出合计编号，**不生成、不下发脚本**；
- 单个合计项可引用十万格以上，多个合计项可以共用大片明细（集合式 SQL，按项编码、
  一次连接算完）。

---

## 1. 快速开始

### Docker Compose（交付的标准启动方式）

```bash
docker compose up --build
# 浏览器打开 http://localhost:8000 ，健康检查 http://localhost:8000/healthz
```

- `docker-compose.yml` 使用 `Dockerfile`（python:3.11-slim + Flask/gunicorn/openpyxl），
  端口 `8000:8000`，产物与任务库持久化在命名卷 `app_instance`（容器内 `/app/instance`）。
- 容器以 `gunicorn --workers 2 --threads 2 --timeout 300 wsgi:app` 启动，与本仓库
  `Dockerfile` 的 CMD 一致。

### 本地直接运行

```bash
python -m venv .venv && . .venv/bin/activate
pip install -r requirements.txt          # 运行依赖
pip install -r requirements-dev.txt       # 可选：pytest/pyyaml
python wsgi.py                            # http://127.0.0.1:8000
# 或：gunicorn -b 0.0.0.0:8000 wsgi:app
```

### 生成演示样例并试跑命令行全流程

```bash
python samples/make_recalc_samples.py     # 输出 samples/generated/recalc/
python cli_recalc.py \
  samples/generated/recalc/monthly_report_ok.xlsx \
  samples/generated/recalc/facts_clean.csv \
  --out-dir /tmp/recalc-demo
```

---

## 2. 输入约定

### 月报 XLSX 模板

沿用旧核对工具的表格约定（解析代码 `app/core/formula.py`、`app/core/layout.py`
原样复用）：

- 工作簿含**明细页**（表名含“明细/数据”）与**合计页**（含“合计/汇总/总计”），
  也可按工作表顺序取前两张；
- 明细页支持两种互为行列换位的版面，上传时默认自动识别（也可手选
  `plant_rows` / `metric_rows`）：
  - `plant_rows`：第 1 行月份（可横向合并）、第 2 行指标，第 3 行起首列水厂号；
  - `metric_rows`：第 1 行水厂号，第 2 行起首列月份（可纵向合并）、第 2 列指标、
    第 3 列起数据；
- 合计页首行为标题，编号列按表头“编号/序号/代码/号”识别（默认第 1 列）；
- 每个合计项只支持一条 `=SUM(明细页!单矩形)`：单参数、单工作表、连续矩形，
  绝对引用 `$`、反向书写、单格引用、带引号工作表名都支持；
  多参数 SUM、非 SUM 函数、跨表、整行/整列引用、一行多公式、无公式行均判为
  **公式无法识别**。

模板明细格里的数值不参与复算——模板只提供“预期键网格”，事实数据全部来自 CSV。
月份写法（`2026-01`、`2026/1`、`2026年1月`、`202601`、Excel 日期）在模板侧与
CSV 侧统一归一化为 `YYYY-MM`（`app/core/keys.py`）；水厂号/指标做 NFKC 与空白折叠。

### 本期事实 CSV

- 首行表头必须包含 `plant,month,metric,value`（大小写/空白不敏感，另兼容
  水厂/月份/指标/数值 等中文表头），列顺序任意，多余列忽略；
- 编码自动识别 UTF-8（含 BOM）/ GB18030 / Latin-1；
- `value` 为空 → 已报且值为 NULL；非空必须是数值（支持千分位），否则报错并指出行号；
- 同一 `(plant, month, metric)` 的多行**原样保留**，即重键来源，装载不去重。

---

## 3. 生成的 SQL 脚本做了什么

网页与 CLI 都调用 `app/core/pipeline.py:run_recalc`，流程为：

1. `template.parse_template`：读模板、展开每个合计项矩形为预期键，做三类停发校验；
2. `sqlgen.write_script`：把计划写成 `recalc.sql` 并落盘；
3. `facts.load_facts_csv`：CSV 装入任务目录 `facts.db` 的 `facts` 表并建键索引；
4. `recalc.execute_script_file`：**用 Python sqlite3 直接执行刚落盘的这份脚本原文**，
   从 `recalc_result` 表读回逐项结果；
5. 导出 `复算结果.csv` 与 `明细键清单.csv`（缺报/重键全量键）。

`recalc.sql` 是纯 SQL（无 sqlite3 点命令），结构：

1. `item_meta`：合计编号、名称、原始公式、归一化矩形、行序；
2. `expected_keys(item_no, seq, plant, month, metric)`：每个合计项的预期键，
   按每 500 行一批 `INSERT` 字面量内嵌（单引号已翻倍转义），并建键索引；
3. `facts` 兜底建表与 `(plant,month,metric)` 索引（已存在则原样使用，**不删数据**）；
4. `fact_key_counts`：`facts` 按键 `GROUP BY` 得 `row_count` 与 `value_sum`；
5. `recalc_result`：`expected_keys LEFT JOIN fact_key_counts` 集合式聚合，输出
   预期键数/已报键数/缺报键数/重键数/重键多出行数/合计值/状态；
   - 缺报数 = `row_count IS NULL` 的预期键数；
   - 重键数 = `row_count > 1` 的**预期键个数**；`duplicate_rows` = 这些键
     超出首行的行数之和；
   - 仅当缺报=0 且重键=0 时 `total_value = COALESCE(SUM(value_sum),0)`，否则 `NULL`；
6. 末尾一条中文别名 `SELECT`，用 `sqlite3` CLI 重定向执行时直接打印结果表。

### 换一批 facts 后脱离网页/工作簿重跑

下载的 `月报复算脚本.sql` 只依赖 `facts` 表，与 XLSX、网页、Python 应用均无关系：

```bash
# 方式 A：仓库自带装载/运行工具（跨平台，无需 sqlite3 CLI）
python tools/load_facts.py 新一期事实.csv facts.db     # 默认重建 facts
python tools/run_sql.py facts.db 月报复算脚本.sql --csv 复算结果.csv

# 方式 B：官方 sqlite3 CLI
python tools/load_facts.py 新一期事实.csv facts.db
sqlite3 -header -column facts.db < 月报复算脚本.sql
```

同一份脚本可重复执行（派生表 `DROP IF EXISTS` 后重建）；多次换批只需重装 facts 再跑。

---

## 4. 网页与 HTTP 接口

| 方法/路径 | 说明 |
| --- | --- |
| `GET /` | 上传页（XLSX + CSV + 版面选择 + 口径说明） |
| `POST /recalc` | 表单提交（`multipart/form-data`）：字段 `template_file`、`facts_file`，可选 `orientation=auto\|plant_rows\|metric_rows`；成功渲染结果页，模板错误在同页红色面板逐条列出合计编号 |
| `POST /api/recalc` | 同流程 JSON 接口；成功返回逐项结果与脚本全文/下载地址，模板错误返回 `422` 与 `{errors:[{number,kind,reason}]}` |
| `GET /jobs/<32位hex>/script` | 下载 `月报复算脚本.sql`（与网页执行的文件逐字节相同） |
| `GET /jobs/<id>/result.csv` | 下载逐项结果 CSV（utf-8-sig） |
| `GET /jobs/<id>/keys.csv` | 下载缺报/重键明细键 CSV |
| `GET /healthz` | 健康检查 `{"ok": true}` |

文件字段名也兼容 `xlsx_file/template` 与 `csv_file/facts`。任务产物在
`instance/jobs/<job_id>/`，24 小时自动清理；`APP_INSTANCE_DIR` 可改实例目录
（Compose 中固定为 `/app/instance`），`APP_SECRET_KEY` 建议生产覆盖。

结果页每个合计项展示：编号、名称、原始公式与矩形、预期键数、**合计值**（异常显式“留空”）、
**缺报键数**、**重键数**（附多出行数）、状态徽章，以及前 100 个缺报/重键键样例
（全量走 CSV）。

---

## 5. 测试

```bash
pip install -r requirements-dev.txt
python -m pytest tests/ -q          # 或 python run_tests.py
```

- `tests/test_formula.py / test_layout.py / test_compare.py / test_large_scale.py`：
  旧解析/核对层回归（合计编号、单矩形 SUM、两种版面、14.4 万格），原样保留并通过；
- `tests/test_recalc_pipeline.py`：键展开、三类停发校验、空值=0、缺报/重键只影响
  对应项、脚本转义、幂等、复制到独立目录换批重跑、`tools/run_sql.py` 子进程；
- `tests/test_recalc_web.py`：Flask 测试客户端覆盖上传页、结果页、脚本/CSV 下载、
  未知任务 404、表单错误、HTML 错误面板、`/api/recalc` 成功与 422；
- `tests/test_large_recalc.py`：单项恰好 100,000 格（500 水厂×10 月×20 指标）
  与 3 个合计项共用同一 10 万格矩形（30 万预期键行）。

---

## 6. 实测结果（本沙箱真实执行记录）

环境：Debian 12，Python 3.11.2，venv 内 Flask 3.1.3 / openpyxl 3.1.5 /
gunicorn 23.0.0 / pytest 9.2.0；Python sqlite3 模块 3.40.1；另下载官方
sqlite3 CLI 3.46.0 交叉验证。

1. **全量测试**：`python -m pytest tests/ -q` → `44 passed in 22.84s`
   （含旧层回归与两个十万格规模测试）；`python -m compileall app tools cli_recalc.py` 通过。
2. **样例正常批次**（`samples/generated/recalc/monthly_report_ok.xlsx` +
   `facts_clean.csv`，6 项 17 个预期键行，含 2 个空值行）CLI 实测：

   | 编号 | 合计项 | 预期键 | 合计值 | 缺报 | 重键 | 状态 |
   | --- | --- | --- | --- | --- | --- | --- |
   | 1 | 一月两厂供水量（W002 空值） | 2 | 100 | 0 | 0 | 可出数 |
   | 2 | W001全部四项 | 4 | 395 | 0 | 0 | 可出数 |
   | 3 | 两厂两月供售水总量 | 8 | 480 | 0 | 0 | 可出数 |
   | 4 | W002二月售水量 | 1 | 45 | 0 | 0 | 可出数 |
   | 5 | W002二月供水量（键值全空） | 1 | **0** | 0 | 0 | 可出数 |
   | 6 | W001一月售水量 | 1 | 90 | 0 | 0 | 可出数 |

   换位版面 `monthly_report_metric_rows.xlsx`（自动识别 metric_rows）结果完全相同。
3. **问题批次** `facts_issues.csv`（缺 W002 二月售水、W001 一月售水重两行、
   含范围外 W999）实测：编号 1=100 照常出数、编号 5=0 照常出数；
   编号 2/6 重键=1 合计留空；编号 4 缺报=1 留空；编号 3 缺报=1 且重键=1 留空；
   范围外 W999 不影响任何项。
4. **三类模板错误**：`monthly_report_bad_formula.xlsx`（编号 9 多参数 SUM）、
   `monthly_report_oob.xlsx`（编号 8，`B3:B99` 95 格越界）、
   `monthly_report_dup_key.xlsx`（编号 7，重复 W001 行被 `B3:B5` 覆盖，
   键 `(W001,2026-01,供水量)` 对应 B3/B5）均被拦截；CLI 退出码 3，
   输出带编号原因且输出目录**不产生 recalc.sql**；网页 POST `/recalc` 返回
   200 错误面板（含编号与类型、无 `/jobs/` 脚本链接）；`POST /api/recalc`
   返回 422 结构化错误。
5. **网页端到端**：用与 Dockerfile 相同的 gunicorn 命令（2 workers/2 threads）
   起在 127.0.0.1:8000，`/healthz` 200；curl 上传干净样例得到结果页与任务链接；
   下载的 `月报复算脚本.sql` 与服务器执行的任务文件 `cmp` 逐字节一致；
   `Content-Disposition` 同时带 ASCII 回退名与 `filename*=UTF-8''…` 中文名。
6. **脱离网页重跑**：把网页下载的脚本复制到独立目录，先后装入
   `facts_issues.csv` / `facts_clean.csv` 两批 facts，分别用
   `python tools/run_sql.py` 与官方 `sqlite3 -header -column facts.db < script.sql`
   执行同一份脚本，结果随批次正确切换；脚本内无任何 Python/工作区路径依赖。
7. **规模**：单项 100,000 格用例端到端 8.35s（生成 4.56 MB 全量内嵌脚本，
   结果合计 100000）；3 个合计项共用同一 10 万格矩形（300,000 预期键行）19.43s，
   三项均正确出数。
8. **Compose 配置核对**：`docker-compose.yml` 经 YAML 解析、服务/端口/卷/健康检查
   与 `Dockerfile` 的 `COPY` 源文件均存在性校验通过；gunicorn 实际启动日志无报错。

---

## 7. 目录结构

```
app/
  web.py                # Flask 路由：/、/recalc、/api/recalc、/jobs/<id>/*、/healthz
  templates/            # base.html / index.html（上传+错误面板）/ result.html
  core/
    formula.py          # 【沿用】合计页读取与单矩形 SUM 解析（未改）
    layout.py           # 【沿用】两种版面表头/合并单元格/键归一（未改）
    keys.py             # 新增：月份/标签跨写法归一化
    template.py         # 新增：模板计划、矩形展开、三类停发校验
    facts.py            # 新增：CSV 编码识别 + 批量装入 facts
    sqlgen.py           # 新增：可独立重跑的 SQLite 脚本生成
    recalc.py           # 新增：执行脚本、读 recalc_result、键明细与 CSV 导出
    pipeline.py         # 新增：网页/CLI 共用编排与 TemplateValidationError
    workbook.py/compare.py/report.py   # 旧两版核对工具核心（cli_compare 与回归测试仍用）
cli_recalc.py           # 新增：无浏览器整流程 CLI（失败退出码 3）
cli_compare.py          # 旧：新旧 XLSX 核对 CLI（保留）
tools/
  load_facts.py         # CSV -> facts.db（换批装载）
  run_sql.py            # 无 sqlite3 CLI 时运行脚本并打印结果
samples/make_recalc_samples.py  # 新增：本任务演示模板与两批 facts
tests/                  # 44 个测试（新增 3 个文件，扩展 builders 兼容三元组）
Dockerfile / docker-compose.yml / requirements.txt / requirements-dev.txt
```

---

## 8. 未完成项与限制（如实说明）

1. **本沙箱没有 Docker 运行时**（无 `docker`/`docker-compose` 二进制、无
   `/var/run/docker.sock`、无 sudo、非特权用户命名空间 `unshare -U` 被拒），
   因此**未能在本机实际执行 `docker compose up --build` 与镜像构建**。已完成的替代验证：
   Compose YAML 与 Dockerfile  COPY 源/健康检查逐项核对；用 venv 中与
   requirements 完全一致的 gunicorn 23.0.0 按 Dockerfile 的 CMD（2 workers、
   2 threads、timeout 300、相同 `wsgi:app`）真实启动并完成全部 HTTP 试跑。
   在带 Docker 的交付环境执行 `docker compose up --build` 即可按第 1 节启动。
2. 公式支持范围沿用业务约定：只认单参数单矩形 `SUM`；更复杂公式（数组、
   跨表、命名区域等）会按“公式无法识别”拦截并给出编号，不会尝试猜测。
3. 月份归一化覆盖常见文本/日期写法；若模板与 CSV 使用本模块未覆盖的极端
   月份字面量，该键会按原样参与连接并表现为缺报，页面/CSV 可直接定位。
4. 本任务未做 git 提交（按约定仅在用户要求时提交）；工作区 git 索引在任务
   开始时即处于“旧文件 staged-delete、工作区文件未跟踪”的状态，全部交付物
   都在工作树中并已通过测试与试跑。
