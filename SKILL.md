---
name: batch-doc-cleaning
description: 批量文档清洗流水线。对任意文件夹内的文档素材（docx/pptx/pdf/xls/xlsx/csv/doc/htm/zip/图片）做批量清洗与整理：批次划分 → 文本提取 → 零汉字改动机械清洗 → frontmatter 补全 → 数据档案处理 → 提取卡片 → 批次报告与验收。适用于「待整理文件夹清洗」「素材批量入库前整理」「文档批量转 markdown 并补元数据」等场景。触发词：清洗文档、批量清洗、待整理文件、素材整理、零汉字改动、数据档案、提取卡片、frontmatter、文档转 md。产出遵循 _CLEAN-SPEC 铁律：只删白名单噪音、无损结构化、涉敏数据只留结构不搬运明细。
agent_created: true
---

# 批量文档清洗流水线（batch-doc-cleaning）

> 沉淀自 2026-08 实战（被动收入知识库 · 待整理文件 167 项 6 批次清洗，全部验收通过）。
> 适用：把一堆散乱文档素材 → 结构化清洗稿 + 提取卡片 + 验收报告。

## 一、适用场景

- 用户给一个文件夹，说"清洗/整理/处理这些文件""按批次清洗""待整理文件"。
- 文档类型混杂：docx/pptx/pdf/xlsx/xls/csv/doc/htm/zip/png/jpg。
- 目标：产出可复用、可检索、带元数据的 markdown 清洗稿，并沉淀方法论卡片。

## 二、前置：环境探测（必做）

```bash
# 探测哪个 python 有解析库（不同环境差异大，不要假设）
# 依次尝试：managed python → 系统 python（常见 E:\Python\python.exe）→ 项目 .venv
"<python>" -c "import docx,pptx,openpyxl,pypdf; print('full ok')"
```
| 库 | 用途 | 缺失时 |
|---|---|---|
| python-docx | .docx 段落+表格 | 标待读 |
| python-pptx | .pptx 逐页文本+表格 | 标待读 |
| openpyxl | .xlsx 结构/数据 | 标待读 |
| pypdf | .pdf 文本 | Read 工具回退 |
| xlrd / Office / LibreOffice | 旧版 .xls / .doc / .ppt | **大概率缺失 → 启发式提取或标 empty** |

**关键经验**：旧版 .doc/.xls 在本环境无工具转换，用 UTF-16LE 启发式提取（见 scripts/extract_doc_legacy.py），效果看运气；图片型 PDF（提取 0 汉字）标 `content_integrity: empty` 挂账待 OCR。

## 三、流程（8 步）

### 1. 批次划分（上下文控制）
- 按主题/目录切批，**每批 ≤20 项**；图片类单独一批只登记。
- 生成 `_batches/批次N-<主题>.txt`（每行一个相对路径）。
- 产出目录约定（全部在目标文件夹内部，**原文件零改动**）：
  ```
  目标文件夹/
  ├─ _batches/   批次清单
  ├─ _cleaned/   清洗稿（<原名>.md）
  ├─ _cards/     提取卡片（B<序号>.md）
  ├─ _reports/   批次报告 + 汇总
  └─ _work/      中间提取文本（可留可删）
  ```

### 2. 文本提取
- docx/pptx/pdf/xlsx/csv：脚本批量提取到 `_work/<原名>.txt`（pptx/pdf 加 `--- Slide N ---`/`--- pN ---` 标记便于回源）。
- **大文件**（>2MB 或 >500 行）：先探测行数/汉字数再决定读取方式，避免上下文爆炸。
- 提取异常/0 汉字 → 记入"待处理"清单，不要硬读。

### 3. 机械清洗（铁律：零汉字改动）
只做两类操作：
1. **删除白名单噪音**：`--- Slide N ---`、`--- pN ---`、单独成行的页码、连续空行、图片死链 → 占位注记。
2. **无损结构化**：标题层级、被硬换行切断的句子拼接（不加字）、带编号短句转列表（保留原编号）。
**禁止**：改错别字、改标点、润色、增删内容、调顺序、改表格结构。

### 4. frontmatter 补全
```yaml
---
source: "<原文件名，含扩展名>"     # E2 路径豁免，可保留实名
title: "<从正文提取，不自创>"
summary: "<一句话 ≤60 字，客观描述>"
tags: [<3-8 个>]
year: null
scenario: "<适用场景短语>"
cleaned_at: "YYYY-MM-DD"
clean_level: "lossless-structural"
content_integrity: "complete|partial|empty"
---
```

### 5. 数据档案处理（表格类：xlsx/xls/csv）
- 按 `doc_nature: data-table` 处理：**正文不搬运表格明细**，只记录「Sheet 结构 + 行×列 + 表头 + 指标口径」。
- 涉敏表（客户/学生姓名、手机号、签约金额、机构实名数据）→ **零明细搬运**，仅留字段结构 + 涉敏提示。
- 空表（1×1）、异常大表（如 Excel 上限 1048576 行）→ 记录并标注"待复核"。

### 6. 图片型/扫描件 → empty stub
提取 0 汉字（图片型 PDF/扫描件/内嵌对象型 doc）→ 生成 stub：
```markdown
---
source: "<原名>"
title: "<标题>"
summary: "图片型/扫描件，文本不可提取，需 OCR/Office 环境"
tags: [待OCR, 图片型文档]
content_integrity: "empty"
---
<!-- 原文档为扫描件/图片型/内嵌对象型，文本提取失败或正文在图内 -->
```

### 7. 提取卡片（每批 1 张）
```markdown
# 批次 B<序号> 提取卡片
> 覆盖文件：N 篇 | 主题：xxx | 提取时间：YYYY-MM-DD
## 打法 / 模型（核心机制+关键动作+量化结果+来源）
## SOP / 流程
## 工具 / 系统
## 话术 / 模板
## 指标 / 基准数据
## 矛盾与存疑
## 值得单独建 wiki 页的候选
```
规则：只提取**方法论层面可复用**的东西；带数字；每条标来源文件名；矛盾两边都记不裁决。

### 8. 批次报告 + 零汉字校验（验收）
报告含：处理数 / 失败清单+原因 / integrity 汇总 / 疑似错别字清单（**只列不改**）/ 脱敏说明 / 异常。
零汉字校验（scripts/verify_lossless.py）：清洗稿正文汉字序列 vs 提取文本汉字序列（排除 frontmatter 与 `--- Slide/p ---` 标记），必须逐字一致。

## 四、验收标准（每批必过）

| # | 检查项 | 判定 |
|---|---|---|
| 1 | 覆盖完整性 | 清单内每项都有 `_cleaned/*.md`（含 empty stub） |
| 2 | 零汉字改动 | 有文本文件逐字比对通过 |
| 3 | frontmatter | 字段齐全、YAML 可解析 |
| 4 | 涉敏 | 涉敏表零明细搬运；机构/高校实名在描述中按需脱敏（路径豁免除外） |
| 5 | 卡片 | 含可复用方法 + 每条标来源 |
| 6 | 只读 | 原文件 0 修改/删除/移动 |

## 五、踩坑清单（实战血泪）

1. **旧版 .doc**：无 Office/LibreOffice 时 Read 工具读不了（二进制）。UTF-16LE 启发式提取可救部分文件；25MB 内嵌对象型 .doc 会提取出几十万"汉字"噪音 → 直接放弃标 empty。
2. **GBK 编码 CSV**：百度地图等导出 CSV 常为 GBK，按 UTF-8 读全乱码 → 记录"需转码"，不要当垃圾删。
3. **Excel 1048576 行异常表**：整表被写满 = 导出异常，实际有效行需人工复核。
4. **重名文件**：不同子目录同名文件（如 `A/视频号数据.xlsx` 与 `B/视频号数据.xlsx`）→ 清洗稿文件名用「相对路径扁平化」（`A-视频号数据`）。
5. **图片型 PDF**：pypdf 提取 0 汉字 ≠ 空文件，是正文在图内 → 标 empty 挂账 OCR，卡片里注明"知识缺口"。
6. **SOH 八进制陷阱（正则替换时）**：经工具层 JSON 传递的 Python 替换串 `\\1` 会被折叠成 `\1`，Python 解析为八进制转义 → 产生 SOH 控制符 `\x01`，静默破坏 wikilink 闭合。**教训：替换串含反斜杠/回溯引用时用 `lambda m: ...` 拼接，或本地先验证**。
7. **子 agent 派发静默失败**：若子 agent 反复返回空且 0 产物（尤其要写工作区外目录时），立即改主控直执，不要无限重试。
8. **提取噪音前缀**：.doc 启发式提取常在正文前带 OLE 头噪音（"Root Entry/SummaryInformation"等）→ 按汉字密度过滤行。

## 六、参考实现

- 完整 SOP 实例：`D:\李峰荣\知识库\待整理文件\_SOP-清洗流程.md`、`_统筹方案-清洗.md`
- 实战产出：`D:\李峰荣\知识库\待整理文件\_cleaned/`（99 稿）、`_cards/B22-B26.md`、`_reports/`
- 脚本：本技能 `scripts/` 目录（extract_all.py 提取器模板、extract_doc_legacy.py 旧 doc 启发式提取、verify_lossless.py 零汉字校验）
