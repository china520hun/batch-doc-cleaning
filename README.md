# 批量文档转 Markdown 流水线（batch-doc-cleaning）

> 一个可复用的**批量文档清洗技能**：把散乱文档素材文件夹 → 结构化清洗稿 + 提取卡片 + 验收报告。
> 沉淀自 2026-08 实战（167 项 6 批次清洗，全部验收通过）。

## 功能

对任意文件夹内的文档素材（`docx / pptx / pdf / xlsx / xls / csv / doc / htm / zip / 图片`）执行 8 步流水线：

1. **批次划分**（每批 ≤20 项，控制上下文；图片类单独一批只登记）
2. **文本提取**（python-docx / python-pptx / openpyxl / pypdf）
3. **零汉字改动机械清洗**（只删白名单噪音 + 无损结构化，铁律：不改一字）
4. **frontmatter 补全**（title / summary / tags / year / scenario / content_integrity）
5. **数据档案处理**（表格类只记录结构 + 指标口径，涉敏数据零明细搬运）
6. **图片型/扫描件 → empty stub**（标待 OCR，不硬读）
7. **提取卡片**（每批 1 张：打法/SOP/工具/话术/指标/矛盾/候选页）
8. **批次报告 + 零汉字校验**（逐字比对，验收标准 6 项）

## 目录结构

```
batch-doc-cleaning/
├─ SKILL.md                     # 主文档：8 步流程 + 验收标准 + 踩坑清单
└─ scripts/
   ├─ extract_all.py            # 批量提取器模板（docx/pptx/pdf/xlsx/csv）
   ├─ extract_doc_legacy.py     # 旧版 .doc 启发式提取（无 Office 时保底）
   └─ verify_lossless.py        # 零汉字改动校验器
```

## 典型产出布局（作用于目标文件夹，原文件零改动）

```
目标文件夹/
├─ _batches/   批次清单
├─ _cleaned/   清洗稿（<原名>.md）
├─ _cards/     提取卡片（B<序号>.md）
└─ _reports/   批次报告 + 汇总
```

## 踩坑清单（实战血泪，SKILL.md §五）

- 旧版 `.doc` 无 Office 环境无法直接读 → UTF-16LE 启发式提取（部分可救）
- GBK 编码 CSV 按 UTF-8 读全乱码 → 标注"需转码"而非丢弃
- Excel 1048576 行异常表（整表写满）→ 需人工复核有效行
- 子目录重名文件 → 清洗稿名用「相对路径扁平化」
- 图片型 PDF 提取 0 汉字 ≠ 空文件 → 正文在图内，标 empty 挂账 OCR
- 正则替换 `\1` 经 JSON 传递会被解析为八进制转义（SOH 控制符）→ 用 `lambda m:` 拼接

## 使用方式

在 WorkBuddy / CodeBuddy 中加载本技能（触发词：清洗文档、批量清洗、待整理文件、数据档案、零汉字改动），对任意文件夹执行即可。也可直接调用 `scripts/` 下的脚本做单步处理。

## License

MIT
