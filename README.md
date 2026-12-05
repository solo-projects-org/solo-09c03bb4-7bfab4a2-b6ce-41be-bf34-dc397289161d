# 布卷复称 · 离线工作簿重量修改与克重重算工具

验收员复称布卷后，在网页上传离线 XLSX，选择汇总页和可改的重量格；
系统校验公式依赖，在线改重量并联动重算克重，最后导出**只含汇总页及重算所需内容**的精简 XLSX。

## 功能与规则

- 技术栈：Flask + openpyxl，纯本地运行，文件不出本机/容器。
- 公式白名单（其余一律判定不支持并退回导出）：
  - 同工作簿 A1 单格引用（`A1`、`$A$1`、`Sheet1!B2`、`'我的 表'!C3`）
  - 数值（整数、小数、科学计数法）
  - 四则运算 `+ - * /`、括号、一元负号
  - 函数（SUM 等）、区域 `A1:A2`、`^`、`%`、字符串、比较运算、外部簿 `[1]`、`#REF!` 等均不支持
- 依赖分析：从汇总页全部非空格 + 选定重量格出发，沿公式做闭包。
  - **循环引用、断链（引用不存在的页/`#REF!`/外部簿）、不支持公式、文本参与算术等数据问题**：
    页面列出“位置（工作表!坐标）+ 类型 + 说明（循环另附完整链路）”，并退回本次导出。
- 受重量影响（live）判定：重量格沿反向依赖可达的公式格。
  - live 公式：导出时**保留公式**，改重量后继续联动；
  - 其余跨页引用：导出时折成源簿已重新算过的数值（常量带括号，保证运算优先级不变）；
  - 输出簿设置 `fullCalcOnLoad`，Excel/WPS 打开即自动重算。
- 导出结构：
  - 汇总页完整保留（值/公式、字体、填充、边框、对齐、数字格式、列宽、行高、合并格、冻结窗格）；
  - 其余页仅保留 live 公式格与重量格，未用到的页（如固定参数页）整页剔除。

## 目录结构

```
app/
  formula.py     受限公式的词法/语法解析、求值、回写渲染
  analyze.py     依赖闭包、问题定位、live 判定、拓扑重算
  exporter.py    精简工作簿导出
  web.py         Flask 路由与任务持久化（runtime/jobs 下 JSON）
  templates/     页面
tools/make_samples.py  样表生成器
samples/generated/     生成后的 4 个样表
tests/           pytest 测试（34 项）
Dockerfile / docker-compose.yml
```

## 用 Docker Compose 启动

```bash
docker compose up --build
# 浏览器打开 http://localhost:8000
```

上传文件、任务和导出结果保存在宿主机 `./runtime/`（容器内 `/app/runtime`）。

## 不用 Docker 的本地运行方式

```bash
pip install -r requirements.txt
python tools/make_samples.py          # 生成样表（首次）
python -m flask --app app.web run --host 0.0.0.0 --port 8000
```

## 操作步骤（以正常样表为例）

1. 首页下载 `sample_fabric_rolls.xlsx`，再选择它上传。
2. 汇总页选 `布卷验收汇总`；重量格填（每行一个，可跨页，多个汇总项可指向同一格）：
   ```
   明细!C2
   明细!C3
   明细!C4
   ```
3. 进入任务页：无问题时显示重量格原值和联动公式（净重、总重量、克重等）。
4. 改新重量 → 点“重算”，页面即时显示重算后的克重；再点“导出 XLSX”。
5. 故障样表（循环/断链/不支持公式）分析后只显示问题清单，导出按钮不出现，本次导出退回。

## 样表说明（`samples/generated/`，由 `tools/make_samples.py` 生成）

| 文件 | 内容 |
| --- | --- |
| `sample_fabric_rolls.xlsx` | 3 个布卷；明细页毛重为可改重量，净重 `=C-B`；汇总页克重 `=明细!D*1000*(1+参数!B1)/明细!E/参数!B2`，参数页为不随重量变化的跨页引用；含同页合计 |
| `sample_circular.xlsx` | 汇总页与明细页跨页互相引用，构成循环，应定位并退回 |
| `sample_broken_link.xlsx` | 引用不存在的“旧版明细”页，断链，应定位并退回 |
| `sample_unsupported.xlsx` | 合计使用 `=SUM(C2:C4)`（函数+区域），应定位并退回 |

## 测试与核对

```bash
pip install pytest
python -m pytest tests/ -q          # 34 项：解析边界、三类阻断、重算联动、导出结构、Web 全流程
```
