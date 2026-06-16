# peds-lit-update — 小儿外科文献进展每月更新工具

一组脚本，为含约 133 条疾病目录的中文小儿外科笔记（`NOTES 目录版.docx`）做**每月** PubMed 文献进展更新：
检索 → 按 JCR Q1+Q2 等规则筛选 → 生成带「添加 / 不添加」勾选列的月度 WORD 汇总 → 经人工勾选后写回原始 `.docx` 笔记对应疾病标题下。

## 脚本说明

| 脚本 | 作用 |
|---|---|
| `list_toc.py` | 从 `NOTES 目录版.docx` 抽取全部 TC 目录条目（中英文双语标签）。 |
| `build_digest_monthly.js` | 按自然月生成「文献进展更新 2026.M.docx」汇总（每病一表，Q1 加粗、基础浅黄底，含 DOI 外链与「添加/不添加」列）。 |
| `build_digest_2026_1.js` | 生成 1 月**完整版**（试点病种标「✓ 已写入」存档 + 新增病种待勾选）。 |
| `build_digest.js` | 旧版 1 月汇总生成器（已被 `build_digest_2026_1.js` 取代，保留备查）。 |
| `writeback2.py` | **（推荐）按小节写回**：把标「添加」的条目分散插入该疾病的「病因/诊断/治疗/预后」等小节，每条 1–2 句总结 + 发表年月日 + 更新日期；用居中双语标题切分疾病节，无对应小节则放标题下小块。默认 DRY RUN，`--write` 写入（先校验 XML；写前请自行备份）。 |
| `writeback.py` | （旧版）把整块【文献进展】插在疾病标题之后；已被 `writeback2.py` 取代，保留备查。 |
| `peek.py` | 解析 PubMed 返回的 JSON，压缩成 `PMID｜期刊｜日期｜类型 + 标题 + DOI + 摘要` 精简记录。 |

## 用法

```bash
npm install                                   # 安装 docx 依赖
python list_toc.py                            # 列出目录全部条目
node build_digest_monthly.js 2026-02 2026-03  # 生成指定月份的汇总
node build_digest_2026_1.js                   # 生成 1 月完整版
python peek.py result.json 120                # 解析 PubMed JSON（摘要截断 120 字）
python writeback2.py                          # DRY RUN：预览每条落到哪个病/哪个小节
python writeback2.py --write                  # 按小节写回原文件（先校验 XML）
```

## 路径配置

脚本默认把数据目录定位为「脚本上一级目录」——把本仓库置于 `NOTE 工作流/_lit/` 下时，会自动指向 `NOTE 工作流/`（其中应有 `NOTES 目录版.docx`）。
如笔记在别处，用环境变量覆盖：

```powershell
$env:PEDS_NOTE_DIR = "D:\path\to\NOTE 工作流"
```

## 依赖

- Node ≥ 18 + `npm install`（docx 9.x）
- Python ≥ 3.9（仅标准库：`zipfile` / `re` / `json` / `xml`）

## 筛选规则（每月一次）

- 来源 **PubMed**；时间窗自 2026/01 起、按**自然月**；排除 **Case Report** 与**政策性/卫生服务类**文献。
- 期刊纳入 **JCR Q1+Q2**（分区为人工判定，仅供核对）；**重临床**（手术/诊断/指南），病因/基础研究每病 **≤1 条**。
- 严禁编造，每条须有真实 **PMID / DOI**。

## 注意

本仓库**只含工具脚本**。笔记原文件 `NOTES*.docx`、生成的「文献进展更新 *.docx」、`node_modules/` 均**不入库**（见 `.gitignore`）。
