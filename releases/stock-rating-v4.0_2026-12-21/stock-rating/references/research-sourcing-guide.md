# 三通道权威投研信源与取数手册 (`research-sourcing-guide` v4.0)

> **核心目标**：为 `stock-rating` v4.0 的 **R7 研究深度硬门禁**提供可落地、可交叉验证、可追溯的高质量信息源采集路径。
> 三通道互补协作：**Alpha派 OpenPai / PaiWork A2A**（A/港/美股深度框架、公告原文与结构化数据）＋ **智堡 `wisburg` MCP**（外资投行研报、电话会纪要与宏观序列）＋ **公开市场靠谱渠道白名单**（监管/协会/临床/行业数据库与一线财经媒体）。

---

## 一、权威性优先级与交叉验证铁律

关键事实冲突时，严格按以下优先级裁定：
1. **官方公告 / 经审计财报 / 监管披露原文**（最高真值：港交所披露易 / 巨潮资讯 / SEC EDGAR / 公司 IR）
2. **官方监管与权威数据库**（药监局 CDE / FDA / ClinicalTrials / 国家统计局 / 海关 / 央行 / NFRA / 国家癌症中心）
3. **公司业绩会 / 投资者日管理层原话**（一手预期口径，须与后续财报交叉验证兑现度）
4. **权威行业协会与专业三方数据**（CRU / SMM / SEMI / CPIA / 中汽协 / QuestMobile / SensorTower / Artificial Analysis / Euromonitor / 中指）
5. **机构卖方研报与可比对标**（获取行业框架、一致预期与多空假设分歧；禁止用二手研报替代一手财报数字）
6. **靠谱深度财经媒体**（补充边际事件与产业链访谈线索，关键数字仍须回溯 1–4 层确认）

---

## 二、通道一：Alpha派（`alphapai-research`）标准接入指南

### 1. 运行环境（必看防错）
- **禁止**使用工作区 `.venv/bin/python3`（Python 3.9，含 `str | None` 语法报错）或系统 Python 调用 `alphapai_client.py`。
- **必须**使用 Alpha派专用虚拟环境（Python 3.12）：
  ```bash
  ALPHAPAI_PY="${ALPHAPAI_PY:-$HOME/.gemini/config/skills/alphapai-research/.venv/bin/python3}"
  ALPHAPAI_CLI="${ALPHAPAI_CLI:-$HOME/.gemini/config/skills/alphapai-research/scripts/alphapai_client.py}"
  ```

### 2. 意图路由硬纪律
- **默认走 PaiWork A2A（`a2a task-send`）**：一切检索、概览、分析、总结、竞对对比、财务穿透、叙事梳理诉求，**统一路由至 PaiWork A2A 异步技能**，不在客户端循环里逐篇调本地按篇计费接口。
- **官方公告与结构化数据直连**：
  - 官方公告原文默认拉取深度解析 **Markdown**（`announcement parsing-download --download-type markdown`）。
  - 结构化行情/财务数据可用 `da-query`。
  - 仅在用户**明确要求下载/导出具体某几篇**纪要/研报/点评原文时，才走本地下载命令。

### 3. 已验证核心 PaiWork A2A 投研技能映射表（实时 `skill-list` 核验）

| 研究环节 | 技能 ID | 技能名称 | 适用场景 |
|---|---|---|---|
| 快速建档 / 公司全景 | `plaza_1` | 公司一页纸 | 首次覆盖 A/港/美股公司全景概览 |
| 财务穿透与排雷 | `plaza_1409` | 公司十页纸-穿透财报分析 | 财报质量、现金流、科目异常诊断 |
| 行业底盘与格局 | `plaza_2` | 行业一页纸 | TAM、产业链价值分布与周期定位 |
| 竞品与可比公司 | `plaza_6` | 可比公司分析 | 竞争对手经营/财务/估值横向对标 |
| 边际变化跟踪 | `plaza_5` | 公司边际变化跟踪 | 产能/订单/价格/份额增量变化 |
| 业绩与公告解读 | `plaza_10` | 业绩/公告/事件点评 | 最新季报/半年报/年报与重大公告 |
| 管理层兑现审计 | `plaza_5544` | 公司交流的兑现度跟踪 | 核验历史指引与承诺的跨期兑现率 |
| 叙事与预期定价 | `plaza_3363` | 叙事分析2.0（个股/行业/市场） | 终局叙事与阶段叙事变化归因 |
| 多空反向验证 | `plaza_8` | 观点Challenge | 质疑并验证核心投资假设漏洞 |
| 创新药管线（Biotech） | `plaza_991` | drug-pipeline-valuation | 患者流模型测算管线峰值销售 |
| 美股 Biotech 催化 | `plaza_4141` | 美股biotech管线催化剂梳理 | 官网投资者关系页管线与催化剂跟踪 |

### 4. 标准调用命令模板
```bash
# 1) 连通性自检
$ALPHAPAI_PY $ALPHAPAI_CLI hello

# 2) 官方公告列表与 Markdown 原文解析（以一手财报/公告为最高真值）
$ALPHAPAI_PY $ALPHAPAI_CLI announcement list --stock-code 01024.HK --page-size 5 --sort-by actual_publish_time --sort-order desc
$ALPHAPAI_PY $ALPHAPAI_CLI announcement parsing-download --id '<ANNOUNCEMENT_ID>' --download-type markdown --output ./ann.md

# 3) PaiWork A2A 异步委派（先 task-send 拿 taskId，再 task-get 轮询）
$ALPHAPAI_PY $ALPHAPAI_CLI a2a task-send \
  --text '请分析快手(01024.HK)近3年分业务结构、可灵AI商业模式及与抖音/视频号/Runway的竞争对比' \
  --skill-ids plaza_6 plaza_5
$ALPHAPAI_PY $ALPHAPAI_CLI a2a task-get --task-id '<TASK_ID>'

# 4) 结构化财务数据自然语言查询
$ALPHAPAI_PY $ALPHAPAI_CLI da-query --question '查询快手科技最新季度营收、毛利、经营现金流与资本开支'
```

---

## 三、通道二：智堡（`wisburg` MCP）分工定位

当环境挂载 `wisburg` MCP 时，重点互补 **外资投行研报、港美股电话会纪要与宏观利率序列**：
- 管理层原话与指引：`list-earning-calls` → `get-report-detail(category="ec")`
- 外资/国内多空分歧与一致预期：`list-company-reports` → `get-report-detail(category="company")`
- 行业专题：`list-institutional-reports` → `get-report-detail(category="ib")`
- 宏观无风险利率与周期指标：`list-macro-series` / `list-macro-series-values`
- 限流与参数纪律（带 `+08:00`、先筛再精选 3~5 篇读详情防 `429`）详见 [wisburg-mcp-guide.md](./wisburg-mcp-guide.md)。

---

## 四、通道三：公开市场靠谱渠道白名单与黑名单

用 `search_web` 或 `browser`（遇 JS 渲染或官方检索页）收集时，优先锁定 Tier 1 与 Tier 2：

### Tier 1 · 官方披露与监管数据库
- **A 股**：巨潮资讯网（cninfo.com.cn）、上交所、深交所、北交所
- **港股**：港交所披露易（hkexnews.hk）
- **美股**：SEC EDGAR（sec.gov/edgar）
- **公司官方**：Investor Relations（IR）官网业绩演示稿、电话会纪要、产品白皮书

### Tier 1 · 分行业权威数据源矩阵（覆盖 8 大原型）
| 行业原型 | 权威行业 / 竞品 / 监管信源 |
|---|---|
| **创新药 (`biotech_pipeline`)** | CDE（药审中心）、NMPA、国家医保局（NRDL）、FDA、EMA、ClinicalTrials.gov、NEJM / Lancet / JCO、ASCO / ESMO / SABCS 摘要、国家癌症中心 / GLOBOCAN / ACS |
| **互联网 / AI (`internet_platform`)** | QuestMobile、SensorTower / data.ai、Similarweb、Artificial Analysis、LMSYS / Chatbot Arena、核心竞品（腾讯/阿里/字节/Meta/Alphabet/OpenAI/Runway）财报与定价页 |
| **周期供需 (`supply_demand`)** | 国家统计局、海关总署、CRU、百川盈孚、卓创资讯、隆众资讯、SMM、CPIA、TrendForce、行业龙头公告扩产排期 |
| **资源矿产 (`resource_mining`)** | 世界黄金协会（WGC）、ICSG、ILZSG、Wood Mackenzie、S&P Global、交易所库存与期货曲线、可比矿企 AISC 季报 |
| **消费连锁 (`consumer_retail`)** | 国家统计局社零数据、Euromonitor、窄门餐眼、极海品牌监测、尼尔森 IQ、魔镜洞察、同业单店/同店 SSSG 披露 |
| **硬科技制造 (`hardtech_orders`)** | 中汽协 / 乘联会、NE 时代、SEMI、IDC、Gartner、Counterpoint、工信部产销、下游核心客户指引 |
| **金融 (`financials`)** | 中国人民银行、国家金融监督管理总局（NFRA）、证监会、中证协、银保信、可比银行/险企/券商年报 |
| **集团 / 地产 (`sotp_rnav`)** | 国家统计局地产开发投资与销售、中指研究院、克而瑞（CRIC）、贝壳研究院、旗下上市子公司公告市值 |

### Tier 2 · 靠谱深度财经与产业媒体
- **综合财经**：财新、晚点 LatePost、第一财经、Reuters、Bloomberg、Financial Times、WSJ
- **垂直产业**：STAT News、FiercePharma、Endpoints News、医药魔方 / 丁香园 Insight、SemiAnalysis、The Information、36氪深度

### Tier 3 · 黑名单（严禁作为模型关键假设依据）
- 股吧 / 雪球 / 东方财富评论区无出处小作文
- 匿名营销号、AI 洗稿内容农场、无发布日期与无原始链接的二手转载
- 把未证实传闻写成确定性事实或盈利预测

---

## 五、5 类标准信源覆盖与 R7 硬门禁对齐清单

| 标准类别 | R7 必选性 | 优先采集通道 |
|---|---|---|
| **`公告/财报`** | **必选（≥1）** | Alpha派 `announcement` Markdown / 披露易 / 巨潮 / SEC EDGAR |
| **`行业数据`** | **必选（≥1）** | 公开市场 Tier 1 行业数据库 / 智堡 `ib` 专题 / Alpha派 `plaza_2` |
| **`竞品/同业`** | **必选（≥1）** | Alpha派 `plaza_6` / 竞对官方财报与定价页 / ClinicalTrials 头对头试验 |
| **`电话会/指引`** | 建议（计入 ≥4/5） | 智堡 `list-earning-calls` / Alpha派 `plaza_5544` / 公司 IR |
| **`卖方/券商`** | 建议（计入 ≥4/5） | 智堡 `list-company-reports` / Alpha派 PaiWork / 公开一致预期 |

### 反注水与反打包规范
1. **去重有效条数**：单业务公司 **≥ 15 条**，多业务集团（`≥3` 分部）与创新药（`rnpv`）**≥ 25 条**；重复标题/名称会被 `dcf_engine.py` 自动剔除计数。
2. **禁止粗暴打包**：单条 `sources[]` 中若合并 4 家及以上券商研报，触发卫生告警；每篇重要研报/公告/纪要/行业表应独立成条，保留 `{id, category, name, date, url}`。
3. **无链接/内部检索标识**：Alpha派或智堡来源在 `url` 字段填标准检索标识（如 `wisburg:#116378` 或 `alphapai:ann:2026-11-19`）；公开网页填真实可访问 URL。
