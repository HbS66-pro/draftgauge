# OOXML 工程踩坑记录

这些条目来自真实中文论文 `.docx` 批处理过程中的踩坑经验，`scripts/docx_audit.py` 与 `scripts/docx_fix.py` 已将对应防线写死在代码中。

---

## 1. 绝不能按“无 `w:t`”删除所谓“空 run”

参考文献编号后的制表符（`w:tab`）、换行（`w:br`）、图片（`w:drawing`）、域标记（`w:fldChar`）所在的 run 都没有 `w:t`。盲目清理空 run 会直接删掉全篇制表符与换行。
- **防线**：拆分 run 时完整保留结构标签到独立兄弟 run；每次改完自动比对改前/改后 `tab`/`br`/`drawing` 计数，只要减少即返回非零退出码并要求从备份回滚。

## 2. 引文域必须区分 `w:instrText` 与可见显示文字

- `w:instrText`（Zotero / EndNote / NoteExpress 等文献管理器的隐藏域指令）里缓存着被引文献元数据，含大量非 ASCII 符号，**绝不能当作正文扫描或修改**。
- 但参考文献列表的可见显示文字（如 `ZOTERO_BIBL` 域内首条文献）本身是读者能看到的文字。若一刀切按“域深度 > 0 全部跳过”，补字体时会漏掉首条参考文献。
- **防线**：编码扫描严格跳过域内；`--refs` 补字体时跳过 `w:instrText`，对域内可见 `w:t` 一并补字体。

## 3. 不能只读段落样式名，必须读直接格式 `w:pPr`

实际稿件里经常出现同一篇论文前半部分用 `Body Text` 样式带首行缩进、后半部分用 `Normal` 样式靠手动格式设行距但漏了缩进。只看样式名会完全漏检，因此 `docx_audit.py` 直接聚合段落级 `w:pPr` 与 run 级 `w:rPr`。

## 4. `w:pPr` 与 `w:rPr` 子元素必须遵守 ECMA-376 sequence 顺序

`python-docx` 默认用 `append` 往 `w:pPr`/`w:rPr` 末尾追加 `w:sz`、`w:spacing`、`w:ind`。Word 打开时通常会宽容忽略，但严格 OOXML Schema 校验器会报出成百上千条 `[Schema]` 错误，部分排版转换器也会读错属性。
- **防线**：`docx_fix.py` 每次写盘后自动执行 zip 级 `normalize_order`，按 ECMA-376 Part 1 §17.3.1.26 / §17.3.2.28 稳定重排所有 XML 部件里的 `w:pPr` 与 `w:rPr` 子元素；`docx_audit.py` 的 A 段也会主动报出乱序数量。

## 5. `tblGrid` 列宽与版心宽度不匹配

部分脚本或模板生成的表格，`tblGrid/w:gridCol` 声明的总宽度远超页面版心宽度，导致表格在 Word 中撑出右边距。`docx_audit.py` 的 E 段会自动核算每个表格的 `tblGrid` 总宽是否超出当前节版心宽度。

## 6. 题目、作者段与前置引题不能混入正文

如果简单把所有 `Normal` 段落都加上首行缩进 2 字符，题目、摘要引题、关键词引题、参考文献标题都会错位。`docx_fix.py` 明确将首段题目、居中大字号段、摘要/关键词/参考文献等前置引题段排除在 `--body` 之外。

## 7. 备份与回滚

- 每次运行 `docx_fix.py` 必须提供 `--backup-dir`，未写盘前先完整备份原 `.docx`。
- 建议分步运行（先 `--fix-encoding`，再排版，再 `--fix-provenance`），每步改动清晰可查。
- 若四项校验出现异常，直接从 `--backup-dir` 拷回原文件，绝不叠加二次脚本硬改。
