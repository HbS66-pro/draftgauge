# DOCX 容器与元数据核查手册（F1–F4 分级）

> 配套工具：`scripts/docx_audit.py --only provenance` 与 `scripts/docx_fix.py --fix-provenance`

---

## 一、定位声明（写报告时必须写明）

容器与元数据层面能核查的是**“哪个软件最后保存了这个文件”**与**“编辑分成几段”**，**不是“字是谁写的”**。
- AI 生成、人工粘进 Word 排版的稿件，容器可以是纯 Word 形态；
- 作者本人用 Python/pandoc 脚本批量排版的稿件，容器会带有明显的程序库指纹。

因此这是**工具痕迹与隐私卫生检查**，而非“AI 作者检测”。

---

## 二、F 级证据分级

文件字段属于确定性事实，与语言层的频率统计彼此独立，不互相换算：

| 级 | 含义 | 可否修正 |
|---|---|---|
| **F1** | 确定性指纹：字段值直接出现生成程序库名（如 `python-docx`、`Aspose`、`pandoc`）或作者名为空 | 可改（改为真实事实或清空自述） |
| **F2** | 强指示：字段间自相矛盾（如自称 Word 但 `Words/Characters` 全为 0、冻结模板时间戳、`cp:revision=1`） | 可在 Word 打开另存以自然刷新，不手工伪造 |
| **X** | 见光死项：批注、`people.xml`、修订痕迹、文档保护、隐藏文字、模板缩略图 | 必须清理 |
| **F3** | 弱指示：`w:rsid` 计数与会话聚类、`lastRenderedPageBreak`、XML 单引号序列化、`custom.xml` | 仅提示，不作定性依据 |
| **F4** | 已否证：常被误传为“AI 铁证”但站不住脚 | 禁止作为改写理由 |

**核心 F4 说明**：文档里没有 `w:rsid` **绝不等于 AI 写作**。LibreOffice、WPS、Google Docs、pandoc 导出的 `.docx` 同样没有桌面版 Word 的 `w:rsid`。

---

## 三、八项核查清单

1. **`docProps/core.xml`**：`dc:creator`、`dc:description`、`cp:lastModifiedBy`、`cp:revision`、`dcterms:created/modified`。
2. **`docProps/app.xml`**：`Application`、`AppVersion`、`Words`/`Characters`/`Paragraphs`/`TotalTime`。
3. **`docProps/thumbnail.jpeg`**：模板预览缩略图，可能泄露原模板作者的文档内容。
4. **`docProps/custom.xml`**：工具自定义属性（如 Zotero 的 `ZOTERO_PREF_1`；正常工具，匿名评审时可按需留意）。
5. **`word/settings.xml`**：`<w:rsid>` 声明数、`w:trackChanges`、`w:documentProtection`。
6. **`word/document.xml`**：`w:rsidR` 会话聚类（最大簇占比与单例段数）、`lastRenderedPageBreak`、`w:ins`/`w:del`/`commentReference`/`w:vanish`。
   - **关于 `rsid`**：微软官方文档明确说明 `rsid` 是**随机值、不含时间与先后顺序信息**；同行评议文献（ScienceDirect 2024, PII S2666281724001458）用的是**共现与聚类**而非“读取编辑时间”。单一孤立段在正常写作中十分常见，只提示不定罪。
7. **敏感部件**：`word/comments.xml` 与 `word/people.xml`（记录批注与合著者姓名）。
8. **序列化特征**：桌面版 Word 通常输出双引号 XML 声明；`lxml` 重写后常为 `<?xml version='1.0'` 单引号声明。

---

## 四、处置红线：什么能改，什么绝对不能改

判断标准只有一句：**改完以后，这个字段说的还是不是事实？**

| 允许（符合事实或清除无关残留） | 禁止（学术不端，脚本不提供支持） |
|---|---|
| 删除 `dc:description` 中的程序库自述 | 伪造或批量注入随机 `w:rsid` 冒充多轮人工编辑 |
| `dc:creator` 填入真实作者姓名 | 回填或编造 `TotalTime` 编辑时长 |
| 删除 `docProps/thumbnail.jpeg` 及其关系/内容类型声明 | 篡改 `created`/`modified` 时间戳制造多日写作假象 |
| 清理批注、修订痕迹、隐藏文字与文档保护 | 手工改写 `Application`/`AppVersion` 冒充桌面版 Word |
| 在真实 Word 中打开并另存一次（自然刷新统计与渲染部件） | 任何伪装编辑历史的操作 |

---

## 五、现实边界说明

多数期刊编辑部与审稿流程并不对投稿 `.docx` 做容器取证；2026 年汇总主流出版商（Elsevier / Nature / Springer / Wiley / Science / JAMA）与 COPE/ICMJE 的编辑部指南（Zenodo 19447994）重心也在文本与图表证据而非容器元数据。做文件层面体检的实际价值是**避免隐私泄露、清理模板与批注残留、确保文档结构合规**，不是“躲避检测”。
