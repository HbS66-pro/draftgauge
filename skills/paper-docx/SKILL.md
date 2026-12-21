---
name: paper-docx
description: 中文学术论文的 Word (.docx) 呈现层与容器层工程体检和修复。覆盖编码与符号归一化（Unicode 花上下标转 Word 格式、同形异码转键盘字符）、中英双字体与版式统一、ECMA-376 XML 元素顺序重排、容器元数据与见光死项（批注/修订/隐藏文字/模板缩略图/rsid 聚类只读报告）体检。强制先备份、保护 Zotero/EndNote/NoteExpress 引用域、改后自动四项校验，绝不伪造 rsid 或时间戳。不做语言润色（归 paper-language）。
---

# paper-docx：学术稿件 Word 呈现层与容器层体检

本技能把 Word 稿件交付前容易踩坑的两层工程问题合在一套确定性脚本里：
1. **呈现与编码层**：Unicode 伪上下标（`m³`、`min⁻¹`）、键盘打不出的同形异码符号（`∶`、`−`、`⌀`）、中英字体混杂、缩进行距两套、ECMA-376 `w:pPr`/`w:rPr` 元素乱序。
2. **容器与元数据层**：生成器自述（`python-docx` 等）、模板缩略图（`docProps/thumbnail.jpeg`）、批注与合著者隐私（`comments.xml`、`people.xml`）、未清理修订痕迹、`w:rsid` 会话聚类只读提示。

> **定位声明**：容器与元数据层反映的是**“哪个软件最后保存了这个文件”**和**“编辑分成几段”**，**不是“字是谁写的”**。禁止把“文件干净”说成“人工写作证明”，也禁止把“无 rsid”说成“AI 证据”。

冲突时的优先级：**目标期刊/学校模板 > 本技能预设（P1/P2） > 一般排版经验**。

---

## 一、五步固定工作流（不可跳过）

1. **问目标与模板**：
   确认这是**期刊投稿手稿（默认 P1）**还是**学位论文（P2）**，以及是否有期刊/学校官方模板。
2. **只读体检（不改文件；脚本位于本技能目录 `<SKILL_DIR>/scripts/` 下）**：
   ```bash
   python <SKILL_DIR>/scripts/docx_audit.py manuscript.docx --out audit_report.txt
   ```
   一次产出 A–E（包结构、编码、符号、排版统一性、体例提示）+ F（容器元数据与见光死项）。可加 `--only format`、`--only provenance` 或 `--json`。
3. **交作者确认改动范围**：
   E 体例层（图表题英文对照、表注位置、量符号斜体、表格 `→` 符号、疑似纯文本未转上下标）和 F3 弱指示默认**只报告、不自动改**，由作者结合学科习惯决定取舍。
4. **备份并安全修复（默认 dry-run，加 `--yes` 才写盘）**：
   ```bash
   # 示例 1：先 dry-run 预览编码规范化
   python <SKILL_DIR>/scripts/docx_fix.py manuscript.docx --backup-dir ./bak_enc --fix-encoding

   # 示例 2：确认无误后写盘（编码 + P1 正文/标题/图表题/页码）
   python <SKILL_DIR>/scripts/docx_fix.py manuscript.docx --backup-dir ./bak_fmt \
       --preset p1 --fix-encoding --body --headings --captions --page-number --yes

   # 示例 3：容器层安全清理（删生成器自述、填真实作者、删模板缩略图）
   python <SKILL_DIR>/scripts/docx_fix.py manuscript.docx --backup-dir ./bak_prov \
       --fix-provenance --author "真实作者姓名" --yes

   # 示例 4：清理中西文/数字间的手动“盘古之白”空格（保留单位与千位空格、域与参考文献）
   python <SKILL_DIR>/scripts/docx_fix.py manuscript.docx --backup-dir ./bak_sp --fix-cjk-spacing --yes
   ```
   每次写盘后脚本会自动做 **ECMA-376 `w:pPr`/`w:rPr` 元素顺序重排**，避免严格校验器报 Schema 错误。
5. **四项自动验收（任一项异常立即用备份回滚）**：
   检查控制台与 `<backup-dir>/fix_log.txt`：
   - **引文域计数**：Zotero / EndNote / NoteExpress 及通用 `fldChar begin/end` 与改前一致；
   - **结构元素计数**：`w:tab`、`w:br`、`w:drawing` 数量不减少；
   - **逐字 diff**：纯排版改动 diff 应为 0；编码改动仅出现在声明替换的符号位置；
   - **包结构校验**：zip 内全部 XML/rels 解析通过；如本机装有独立校验器（如 `officecli validate`），建议追加复验。

---

## 二、硬边界与伦理红线

### 内容与结构保护
1. **绝不修改文字内容**：不增删词语、数据或引用。
2. **区分域指令与可见文字**：`w:instrText`（Zotero/EndNote/NoteExpress 缓存的文献元数据）绝不修改、不报虚警；域内可见显示文字（如参考文献表首条）在 `--refs` 时一并补齐字体。
3. **保护非文字 run**：含 `tab`/`br`/`cr`/`sym`/`drawing`/`pict`/`object`/`fldChar` 的 run 永不误删。
4. **题目与前置标签不入正文**：全文首段题目、居中大字号段、摘要/关键词/参考文献引题不加正文首行缩进。
5. **回滚原则**：出异常直接从 `--backup-dir` 拷回原文件，不要“再跑一次脚本试图改回去”。

### 容器清理的伦理红线（判据：改完以后，字段说的还是不是事实？）
- **允许做**：清空 `dc:description` 中的程序库自述；在 `dc:creator` 填入**真实作者名**；删除不属于本稿的 `docProps/thumbnail.jpeg` 及关联声明；在 Word 中手动清除批注/修订/隐藏文字/保护并另存一次。
- **严禁做（学术不端，脚本不提供此类开关）**：
  - 禁止伪造或批量注入随机 `w:rsid` 冒充多轮编辑；
  - 禁止回填或编造 `TotalTime` 编辑时长；
  - 禁止篡改 `created`/`modified` 时间戳序列；
  - 禁止手工篡改 `Application`/`AppVersion` 冒充桌面版 Word。

---

## 三、按需查阅的参考手册

- 规格预设（P1 期刊手稿 / P2 学位论文 / P3 国标参考）与 OOXML 换算表：`references/format-specs.md`
- 键盘可输入符号铁律与同形异码清单：`references/symbol-table.md`
- F1–F4 容器元数据核查手册与外部先例：`references/provenance-guide.md`
- 工程踩坑记录（run 白名单、域深度、`tblGrid`、ECMA-376 顺序）：`references/known-pitfalls.md`
