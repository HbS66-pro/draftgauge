# draftgauge 实测基准报告

本报告由 `benchmarks/run_bench.py` 从确定性合成样本运行生成，数据对应 `benchmarks/results.json`。

## 运行环境（脱敏）

- 操作系统：`Windows`
- 架构：`AMD64`
- CPU 核心数：`20`
- Python 版本：`3.13.9`
- 重复次数：`5`

## 复现命令

```bash
python benchmarks/run_bench.py --out-dir benchmarks --repeats 5
```

## Track 1：`paper-docx` 体检与修复

- 覆盖脚本：`scripts/docx_audit.py`、`scripts/docx_fix.py`
- 自动修复闭环率：**9/9 (100.0%)**
- 保护项误改率：**0/12 (0.0%)**
- 只读阻断项（`X` 级）检出率：**4/4**（保留给作者在 Word 中人工处理）

| 步骤 | 中位数 (ms) | P95 (ms) | 最小 (ms) | 最大 (ms) |
|---|---:|---:|---:|---:|
| 改前 `docx_audit.py` | 303.50 | 315.82 | 283.02 | 315.82 |
| `docx_fix.py --yes` | 394.82 | 474.97 | 392.43 | 474.97 |
| 复检 `docx_audit.py` | 278.00 | 329.06 | 269.37 | 329.06 |
| 完整闭环总耗时 | 995.16 | 1085.09 | 947.20 | 1085.09 |

自动修复核对项涵盖 Unicode 上下标、不可见字符、正文同形异码、中西文手动空格、ECMA-376 顺序、生成器自述、空作者名与模板缩略图。
保护核对项涵盖备份 SHA-256、Zotero 域数量与 `instrText` 原文、`w:tab`、单位空格、千位空格、参考文献变音字母及纯文本化学式 `Al2O3`。

## Track 2：`paper-language` 规则检出与手改 Diff

- 覆盖脚本：`scripts/lint_draft.py`、`scripts/diff_revisions.py`
- `lint_draft.py` 规则检出率（Recall）：**23/23 (100.0%)**
- `lint_draft.py` 豁免误报率：**0/18 (0.0%)**
- `lint_draft.py` 耗时：中位数 **123.68 ms** / P95 **154.37 ms**
- `diff_revisions.py` 场景校验：**6/6 (100.0%)**
- `diff_revisions.py` 耗时：中位数 **103.32 ms** / P95 **129.06 ms**

## 负向边界拦截

- 拦截通过率：**12/12 (100.0%)**（满足预期非零退出码、无 `Traceback` 且原文件 SHA-256 未变）

| 用例 | 退出码 | 预期 | 无 Traceback | SHA-256 未变 | 结果 |
|---|---:|---:|---|---|---|
| `docx_audit_missing_file` | 1 | 1 | 是 | 是 | 通过 |
| `docx_audit_empty_docx` | 1 | 1 | 是 | 是 | 通过 |
| `docx_audit_corrupt_docx` | 1 | 1 | 是 | 是 | 通过 |
| `docx_audit_invalid_flag` | 2 | 2 | 是 | 是 | 通过 |
| `docx_fix_missing_backup_dir` | 2 | 2 | 是 | 是 | 通过 |
| `docx_fix_invalid_preset` | 2 | 2 | 是 | 是 | 通过 |
| `docx_fix_corrupt_docx` | 1 | 1 | 是 | 是 | 通过 |
| `lint_draft_missing_file` | 1 | 1 | 是 | 是 | 通过 |
| `lint_draft_unsupported_ext` | 1 | 1 | 是 | 是 | 通过 |
| `lint_draft_invalid_utf8_lexicon` | 1 | 1 | 是 | 是 | 通过 |
| `lint_draft_invalid_flag` | 2 | 2 | 是 | 是 | 通过 |
| `diff_revisions_missing_file` | 1 | 1 | 是 | 是 | 通过 |

## 范围边界与已知现象

- 本套件使用确定性合成 `.docx`、Markdown 和 `domain_lexicon.json`，未包含真实版权 PDF 语料。
- 未覆盖 `scripts/discover_pdfs.py` 与 `scripts/corpus_stats.py` 的 PDF 批扫吞吐，也不测试 `jieba` 外部词典性能（固定 `--tokenizer builtin`）。
- `docx_fix.py` 按设计不删除批注（`word/comments.xml`）、修订痕迹（`w:ins` / `w:del`）与隐藏文字（`w:vanish`），这些项由 `docx_audit.py` 标为 `X` 交由作者处理。
- 非法 UTF-8 的 `.md` 会触发容错替换（`errors='replace'`），`lint_draft.py` 返回 `0`、`diff_revisions.py` 返回 `0`。均无 `Traceback` 且原文件未变。
- 非法 UTF-8 的 `--lexicon` JSON 返回退出码 `1`，无 `Traceback` 且原文件未变。
