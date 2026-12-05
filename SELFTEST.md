# 本次改动自测报告（新旧复称模板克重核对）

日期：2026-12-05 ｜ 工作区：`/workspace`

## 一、做了什么（对照需求逐项）

在既有“上传 → 分析选格 → 改重量重算 → 导出”工具上，新增**新旧两个复称任务逐档克重核对**能力，
并保留原有全部功能与 34 项旧测试。

### 新增/修改文件

| 文件 | 改动 |
| --- | --- |
| `app/verify.py`（新增） | 秤量规格严格解析（整数克、0–100000、分度>0、下限≤上限）、秤档枚举；`Decimal`（60 位精度）精确求值器与目标格依赖闭包递归求值；`run_check` 逐档比对，首异常即停并产出最小异常读数 + 两边克重/出错格址；`match_tier` 与 `compute_switch_hint` 实现“在通过秤档 + 其余重量为源值”的换模板提示判定 |
| `app/formula.py`（修改） | `Num` AST 增加 `text` 字段保留十进制字面量原文（如 `0.085`、`2.5e1`），供精确运算；float 旧链路行为不变 |
| `app/web.py`（修改） | 新增 `GET /verify`、`POST /verify/run`、`GET /verify/latest`；新增核对记录原子持久化 `runtime/verify/latest.json` 与任务 JSON 指纹（sha256）新鲜度判定；`/jobs/<id>` 注入最近记录卡与初始提示；`/jobs/<id>/recalc` 的 AJAX/备用页响应携带 `hint`；新增 `GET /jobs/<id>/reanalyze` 预填重分析；`/analyze/<id>` 保存原始文件名；记录写入仅在完整跑完后发生，录入错误/异常均不覆盖旧记录 |
| `app/templates/verify.html`（新增） | 核对表单：旧/新任务下拉（JS 按任务填充重量格与克重公式格，表头含“克重”者标 ★ 并默认选中）、整数克三参数、档位预览、提交态；无 JS 时可直接 POST 显式坐标 |
| `app/templates/verify_result.html`（新增） | 通过：全部秤档标签与明细、跳转旧任务试算；未通过：最小异常档、两边克重或出错格址+错误说明；记录失效标记 |
| `app/templates/job.html`（修改） | 旧任务页顶部“最近一次完整核对”卡（通过/未通过/失效徽标、参数、两侧选择、异常摘要、新任务链接）；联动公式表新增“换模板核对提示”列，AJAX 重算后按所核克重格渲染/清除提示；新增“重新分析”按钮；所核格不在联动表时另有提示位 |
| `app/templates/setup.html`（修改） | 支持预填汇总页/重量格与原始文件名，服务于重新分析 |
| `app/templates/index.html`、`base.html`、`recalc.html`（修改） | 首页新增核对入口卡与两份对照样表下载行；顶栏新增“新旧模板克重核对”导航与提示样式；无 JS 重算页显示 hint |
| `tools/make_samples.py`（修改） | 新增 `sample_template_old.xlsx`（旧模板：旧模板汇总/旧模板明细/旧模板参数）与 `sample_template_new.xlsx`（新模板：新模板汇总/新模板记录），同卷同数据、结构与公式链不同；注册进生成器（Docker 构建会自动生成） |
| `tests/test_verify.py`（新增，25 个用例） | 规格边界、档位枚举、kg↔g 精确映射、Decimal 优于 float 的等价公式、Web 全流程、记录保留/中断保留、同任务/错选拒绝、不一致与除零出错格址、提示的三种触发/不触发条件、篡改记录、重新分析失效与重核恢复、首页与样表下载 |
| `README.md`、`SELFTEST.md` | 功能/操作/样表/测试文档与本报告 |

### 需求点与实现对应

1. 网页从新旧两个复称任务各选一个可改重量格 + 一个汇总克重公式格 → `/verify` 两栏下拉，
   选项来自各任务分析结果中合法的 `weight_keys` 与汇总页可解析公式格。
2. 整数克上下限/分度，范围 0–100000、分度>0 → `parse_spec` 严格整数解析，前后端均有约束。
3. 两边重量格用千克 → 每档注入 `Decimal(档g)/1000`。
4. 秤档规则 → `range(lower, upper+1, step)`，与“从下限起每隔分度、下一档超上限即止”一致。
5. 其他输入沿用源簿 → 精确求值器对未覆盖格一律取源簿数值/缓存。
6. 沿用现有公式范围 + 十进制精确值 → 复用同一套受限解析 AST；新增 Decimal 求值，
   数值格经 `Decimal(str(float值))` 还原录入十进制，公式字面量用原始文本。
7. 每档两边可算且相等才通过；否则报告最小异常读数与两边克重/出错格址 → 升序扫描首异常即停，
   报告 `first_bad_tier_g/tier_kg` 与每侧 `{state:ok,value}` 或 `{state:error,cell,message}`。
8. 保存最近一次完整核对并在旧任务页显示；录入有误/中断保留上次记录 →
   `runtime/verify/latest.json` 原子写；校验失败与运行异常只 flash+重定向，不写文件；
   旧任务页 `job_view` 服务端渲染记录卡。
9. 旧任务试算提示条件（新重量恰在通过秤档 + 其余重量源值）→ `compute_switch_hint`，
   接入 AJAX recalc JSON 与备用页、job 页初始渲染。
10. 任一任务重新分析后须重新核对通过才恢复 → 记录存两任务 JSON sha256 指纹，
    `record_is_fresh` 校验；重分析覆盖 JSON 即失效，提示关闭，新核对覆盖记录后恢复（有测试与实测）。
11. Docker Compose 可启动网页 + 两份可对照样表 → `docker-compose.yml`/`Dockerfile` 未改结构，
    依赖版本与本地实测一致；样表由镜像构建步骤生成并在首页提供下载。

## 二、实测结果

### 1. 自动化测试

环境无系统 pip，已将 `flask==3.1.3`、`openpyxl==3.1.5`、`pytest` 等 wheel 解到 `/tmp/pylibs`
（仅测试用，不改动 `requirements.txt` 与镜像构建）。

```
$ PYTHONPATH=/tmp/pylibs python3 -m pytest tests/ -q
59 passed in 1.34s
```

其中原 34 项全部继续通过（无回归），新增 `tests/test_verify.py` 25 项全部通过。

### 2. 样表生成与引擎核对

```
$ PYTHONPATH=/tmp/pylibs python3 tools/make_samples.py
written: samples/generated/sample_fabric_rolls.xlsx
written: samples/generated/sample_template_old.xlsx
written: samples/generated/sample_template_new.xlsx
written: samples/generated/sample_circular.xlsx / _broken_link.xlsx / _unsupported.xlsx
```

- 对照样表按推荐参数（20000–30000 g，分度 1000，11 档）核对：`passed=true, tiers_total=11`。
- 全范围压力：`0–100000 g、分度 1`（100001 档，两侧各一次闭包精确求值）约 **3.7 s** 完成且全部相等；
  1001 档约 0.06 s。
- 精确性验证：`24.0*0.3 != 24.0*0.1+24.0*0.2`（float 为 7.199999999999999 vs 7.200000000000001），
  而两条等价十进制公式在 Decimal 核对下通过。
- 异常路径：构造“旧不减皮重/新减皮重”簿，首异常 0 g，两侧值 `0` 与 `-13.02` 正确；
  构造档内除零簿（源值正常、500 g 档净重为 0），报告 `500 g`、出错格址 `汇总!A2：除数为零`。

### 3. 真实 HTTP 端到端（Flask 开发服务器，127.0.0.1:8123，curl 驱动）

脚本 `/tmp/pywork/e2e.sh` 完整走了：下载两份样表 → 上传/分析旧新任务 → `/verify` 选格
（JS 数据内嵌 JSON 校验合法，旧任务 13 个汇总公式、默认克重格 `旧模板汇总!E2`；
新任务 7 个、默认 `新模板汇总!C2`）→ 提交核对通过 11 档并写 `latest.json` →
旧任务页记录卡/有效徽标/新任务链接 → AJAX 重算 `C2=25`（25000 g 档）返回 hint
（含新任务 ID、`sample_template_new.xlsx`、`新模板汇总!C2`）→ `25.6` 无提示 →
改 C3/C4 无提示 → 分度 0 返回 302 且记录 ID 不变、flash 显示“上次完整核对记录已保留”
（cookie 会话验证）→ 旧任务重新分析后旧页显示“记录已失效，提示已关闭”、重算 hint=null →
重新核对通过后 hint 恢复。

```
==== E2E RESULT: pass=23 fail=0 ====
```

服务器日志无 traceback/500；`/`、`/verify`、`/verify/latest`、两个任务页、`/jobs/<id>/reanalyze`
均 200；两个内联脚本经 `node --check` 语法通过。

### 4. Docker 配置核对

- `Dockerfile` 基于 `python:3.11-slim`，安装 `requirements.txt`（flask 3.1.3 / openpyxl 3.1.5，
  与本地实测版本一致），复制 `app/tools/samples` 并在构建时执行 `python tools/make_samples.py`
  （该步骤已在本地用同版本 openpyxl 实测成功），CMD 与 compose 端口/健康检查不变。
- `docker-compose.yml` 仍将 `./runtime` 挂到 `/app/runtime`，核对记录与任务 JSON 持久化路径
  `runtime/verify/latest.json` 落在挂载卷内。

## 三、未完成项 / 环境限制

1. **本沙箱没有 Docker**（`docker`/`docker compose` 均不存在，也无 `/var/run/docker.sock`，
   且无 root/sudo 安装守护进程），因此**未能在本机实际执行 `docker compose up --build`**。
   已用与镜像相同的 Python 3.11、相同依赖版本直接运行 Flask 应用并完成上述 HTTP 自测；
   Docker 构建/启动需在有 Docker 的验收环境执行 `docker compose up --build` 后访问
   `http://localhost:8000` 复核（预期与本地 8123 端口实测一致）。
2. 未做真实浏览器截图/点击（环境无浏览器）；页面交互逻辑由 Node 语法检查、
   Flask 测试客户端（含 JS 不参与的直接 POST）与 curl 全流程覆盖。
3. `runtime/` 内保留了本次自测产生的任务与一份通过的 `latest.json`（位于 gitignore/
   dockerignore 的挂载数据目录），不影响镜像与代码；验收时可直接看到一条演示记录，
   也可删除 `runtime/verify/latest.json` 与对应任务后从首页样表重新走一遍。
4. 需求未要求提交 git commit，故未创建提交；工作区改动均在文件中。
