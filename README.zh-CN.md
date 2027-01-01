# draftgauge（稿件标尺）

[English](README.md)

面向学术稿件的两把尺子：**基于本地文献库的学科语言标尺**，以及**确定性的 Word（`.docx`）呈现与容器标尺**。

全部检测与比对脚本均为只读。任何写盘修改都要求先指定 `--backup-dir` 备份。脚本默认只做 dry-run 预演，加 `--yes` 才真正写入，并在写完后自动核对引文域、结构元素、逐字 diff、参考文献自洽与全包 XML 解析。

> 当前版本面向中文学术论文、综述与学位论文（国标 GB/T 与 `.docx` 投稿流程）。整体结构不绑死语种，后续方便扩展英文或 LaTeX 场景。

---

## 解决什么问题

- **通用提示词让论文写得像外行。** 不同学科对符号、引文和论证的习惯差异很大，套用通用规则很容易偏离目标期刊写法。`draftgauge` 帮你定位本地参考 PDF（不限文献管理器），选出 8–12 篇不同第一作者的论文，提炼可复用的 `domain-profile.md` 和领域词表 `domain_lexicon.json`。
- **盲目“去 AI 味”容易把正常论文改坏。** 不少降 AI 工具会强行制造句长参差、拆段或删掉“可能”“通常”等限定词，还会漏掉“首次”“唯一”等审稿高危断言。`skills/paper-language` 用实测禁令层拦住这类误改，同时补齐排他断言与证据溯源检查。
- **Word 稿件里藏着肉眼看不出的工程隐患。** 经 AI 或脚本处理过的 `.docx` 文件，常混有伪上下标、键盘打不出的同形异码、字体混乱、批注残留或模板缩略图。`docx_audit.py` 与 `docx_fix.py` 能在不碰坏引文域的前提下完成确定性排查与修复。
- **人工对照手改稿与初稿耗时且易受噪声干扰。** 作者亲手修改初稿后，逐段对照原文和 AI 草稿需要大量复制粘贴。`diff_revisions.py` 能自动过滤引文改号和 Word 内部噪声，输出精简的只读改动对照表，方便沉淀个人写作偏好。

---

## 安装与常用流程

环境要求为 Python 3.9+。

```bash
git clone https://github.com/HbS66-pro/draftgauge.git
cd draftgauge
pip install python-docx lxml

# 可选：本地 PDF 发现与语料统计需要（二选一）
pip install PyMuPDF
# 或：pip install pypdf

# 可选：提升中文领域词表与疑造词抽取精度（未安装时自动回退内置 n-gram）
pip install jieba
```

如需作为 Agent Skill 使用（适用于读取 `SKILL.md` 的 Agent），将 `skills/paper-language/` 或 `skills/paper-docx/` 复制或链接到对应 Agent 的 skills 目录即可。

### 快速试跑（无需真实稿件）

生成合成的 `demo_paper.docx` 和 `demo_draft.md`，依次跑通体检、修复、复检和文本检查：

```bash
python examples/make_demo_files.py --out-dir ./demo_out
python scripts/docx_audit.py ./demo_out/demo_paper.docx
python scripts/docx_fix.py ./demo_out/demo_paper.docx --backup-dir ./demo_out/bak \
    --preset p1 --fix-encoding --fix-cjk-spacing --fix-provenance --author "Demo Author" --yes
python scripts/docx_audit.py ./demo_out/demo_paper.docx
python scripts/lint_draft.py ./demo_out/demo_draft.md
```

### 流程一：从本地参考 PDF 建立学科语言基线

```bash
# 1. 只读探测工作区、常见文献管理器和下载目录中的 PDF
python scripts/discover_pdfs.py --auto

# 2. 排查选定目录并挑出 10 篇不同第一作者的精读样本
python scripts/discover_pdfs.py /path/to/papers --select 10 --exclude-pattern "草稿|draft" --json --out candidates.json

# 3. 批量统计学科硬惯例，导出 domain_lexicon.json 与句长基线
python scripts/corpus_stats.py --file-list candidates.json --out corpus_stats.md --lexicon-out domain_lexicon.json

# 4. 对初稿或修改稿做只读机械检查（支持 .md / .txt / .docx）
python scripts/lint_draft.py draft.md --profile domain-profile.md --lexicon domain_lexicon.json --out lint_report.md
```

### 流程二：投稿前排查并修复 `.docx` 稿件

```bash
# 1. 只读输出编码、排版、体例与容器元数据报告
python scripts/docx_audit.py manuscript.docx --out audit_report.txt

# 2. 预演编码规范化（默认 dry-run，不修改原文件）
python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_enc --fix-encoding

# 3. 确认后写入（编码 + 期刊手稿预设 P1，自动备份并校验）
python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_fmt \
    --preset p1 --fix-encoding --body --headings --captions --page-number --yes

# 4. 清理程序库自述与模板缩略图，写入真实作者名
python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_prov \
    --fix-provenance --author "作者姓名" --yes
```

### 流程三：对比 AI 初稿与作者手改稿

```bash
# 只读生成段落、句子与表格改动表，默认跳过参考文献并忽略纯 [n] 改号
python scripts/diff_revisions.py baseline.docx revised.docx --ignore-cite-nums --out diff_report.md

# 也可输出 JSON，便于脚本继续处理
python scripts/diff_revisions.py baseline.md revised.md --json
```

---

## 模块与脚本总览

| 组件 | 读什么 | 改什么 | 职责 |
|---|---|---|---|
| `scripts/discover_pdfs.py` | 本地目录、Zotero sqlite 只读副本、EndNote / NoteExpress / 知网研学 / Mendeley 与下载目录 | 不改原文件（仅 `--out` 写清单） | 定位本地 PDF，跳过扫描件与超长学位论文，提醒排除自稿，按不同第一作者选出精读样本 |
| `scripts/corpus_stats.py` | 本地 PDF 目录或 `--file-list` JSON/TXT | 不改原文件（仅 `--out` / `--lexicon-out` 写报告） | 统计数值变化写法、引文挂载、直径与范围符号、单位空格、冒号/斜杠/`亦` 基线、一级标题、限定词密度、DF≥3 领域词表与句长 P50–P98 基线 |
| `scripts/lint_draft.py` | `.md`、`.txt` 或 `.docx` 草稿（可选 `domain-profile.md` / `domain_lexicon.json`） | 不改原文件（仅 `--out` 写报告） | 只读检查数值箭头、伪上下标/异体符、排他断言、百分点口径、黑话/元写作泄漏、压缩括号、汉字斜杠、叙述冒号、`亦` 频率、中西文空格、疑造词与 P95+ 过载长句 |
| `scripts/diff_revisions.py` | 基线稿与手改稿（`.docx` / `.md` / `.txt`） | 不改原文件（仅 `--out` 写报告） | 只读比对段落、句子与表格差异，识别拆段、并段、移段、拆句与合句，过滤修订删除线、域指令与纯 `[n]` 改号噪声 |
| `scripts/docx_audit.py` | 单个 `.docx` 或目录 | 不改原文件（仅 `--out` 写报告） | 只读检查包结构、ECMA-376 顺序、编码符号、排版统一性、体例提示与 F1–F4 容器元数据 |
| `scripts/docx_fix.py` | 目标 `.docx` | 写备份与 `fix_log.txt`；加 `--yes` 才改写目标 `.docx` | 伪上下标转 `vertAlign`、同形异码归一化、`--fix-cjk-spacing` 清理多余手动空格、P1/P2 排版统一、XML 顺序重排与事实级元数据清理 |
| `skills/paper-language/` | `SKILL.md` 与 `references/` | 在用户论文目录生成 `domain-profile.md` | 编排跨作者语料提炼、Claim-Evidence Map 证据起草、审稿清单、实测禁令护栏与双层写作档案沉淀 |
| `skills/paper-docx/` | `SKILL.md` 与 `references/` | 经用户确认后调用 `docx_fix.py` | 五步 Word 交付流程（问预设 → 扫描 → 确认 → 备份修复 → 校验） |

---

## 工作机制与边界

### PDF 查找与跨作者选样
- **探测顺序**：`--auto` 先扫当前工作区（深度 ≤ 4），再只读检查 Zotero、EndNote（`*.Data/PDF`）、NoteExpress、知网研学与 Mendeley 默认路径，以及下载和桌面下 PDF ≥ 3 篇的子目录。读取 Zotero 数据库前会先拷贝到临时目录并以只读模式打开，不锁客户端。
- **过滤口径**：总字符少于 300 或页均少于 80 字符的 PDF 判为纯扫描件跳过。默认 `--max-pages 30` 以排除学位论文和教材，需要纳入时可传 `--max-pages 120`。
- **作者识别与预警**：结合知网文件名后缀、Zotero 重命名格式、首页作者行与 PDF 元数据抽取第一作者。若不同第一作者少于 6 位，脚本会输出样本偏薄警告。

### 文本检查、词表与手改 Diff
- **词表启停阈值**：`lint_draft.py` 在 `--profile` 同目录存在 `domain_lexicon.json` 时会自动加载。若词表基于少于 20 篇中文论文生成，脚本会自动跳过零频或极低频验词，避免误报。
- **句长预警边界**：极端过载长句检测默认阈值为 `max(120, 语料P95)` 字，且需同时满足至少 4 个逗号且无分号。该功能仅提示可读性过载，不用于强行调节句长节奏。
- **Diff 噪声隔离**：`diff_revisions.py` 读 `.docx` 时跳过 `w:del`、`w:delText`、`w:instrText` 与 `fldChar` 指令段，忽略 `w:proofErr` 导致的碎 run 切分，跨段跟踪域状态，并对合并单元格做去重处理。默认跳过参考文献，可用 `--include-refs` 启用。
- **机械检查覆盖面**：`lint_draft.py` 负责数值箭头、Unicode 伪上下标与同形异码（`∶`、`−`、`⌀`、`µ` 等）、排他断言、百分点口径、压缩括号、汉字斜杠、叙述冒号、`亦` 密度、中西文手动空格、AI 介词压缩包、因果主干断裂与裸放连字符英文术语。语义和逻辑仍须由作者结合 `references/review-checklist.md` 判断。

### DOCX 处理原则与脚本接口
- **域隔离与结构保护**：`docx_audit.py` 与 `docx_fix.py` 的编码扫描和替换跳过 `w:instrText`（兼容 Zotero、EndNote、NoteExpress 与 Word 原生域）。`--refs` 补字体时会对域内可见文献文字一并处理。拆分 run 处理上下标时保留 `w:tab`、`w:br`、`w:cr`、`w:sym`、`w:drawing` 等元素。
- **中西文空格清理边界**：`--fix-cjk-spacing` 仅删除汉字与数字、西文、希腊符号间的多余手动单空格，保留国标单位空格（如 `530 kW`）、千位空格（如 `6 357`）、标题与题注编号、参考文献及英文段落。
- **ECMA-376 顺序重排**：每次写盘后，`docx_fix.py` 会按 ECMA-376 Part 1 顺序稳定重排全部 XML 部件中的 `w:pPr` 与 `w:rPr` 子元素。
- **自动化接口与退出码**：`discover_pdfs.py`、`corpus_stats.py`、`lint_draft.py`、`diff_revisions.py`、`docx_audit.py` 均支持 `--json` 与 `--out`。退出码约定为：`0` 成功、`1` 输入/依赖/读写错误、`2` 参数解析错误（如缺少必填 `--backup-dir` 或非法 `--preset`）或 `docx_fix.py` 写后校验异常（请用 `--backup-dir` 内备份回滚）。

### 常见疑问

- **`docx_fix.py` 会不会直接覆盖原稿？** 默认不会。脚本默认处于 dry-run 预演模式，且强制要求传入 `--backup-dir` 先保存原始副本；只有显式加 `--yes` 才会写盘。
- **还没攒够 10 篇参考 PDF 能不能先用？** 可以。`docx_audit.py`、`docx_fix.py`、`diff_revisions.py` 和 `lint_draft.py` 基础规则无需 PDF 即可运行；低频验词需语料满 20 篇中文文献才启用。
- **脚本会不会联网或上传论文？** 不会。全部 6 个脚本均在本地运行，不调用外部接口。

### 常见报错

- **`Neither PyMuPDF (fitz) nor pypdf is installed`**：安装任意一个 PDF 解析库即可，`pip install PyMuPDF` 或 `pip install pypdf`。
- **`jieba is not installed`**：仅在显式指定 `--tokenizer jieba` 时报错。可运行 `pip install jieba`，或改回默认 `--tokenizer auto` 自动回退内置 n-gram。
- **`Invalid --file-list` / `Invalid --exclude-pattern`**：检查清单 JSON 是否含 `valid_paths`（字符串列表）或 `recommended_sample`（含 `path` 的对象列表），或修正正则表达式括号与转义。
- **`lexicon_status: skipped_too_few_papers`**：当前词表中文文献少于 20 篇，系统自动停用低频验词防误报。扩充语料后重跑 `corpus_stats.py`，或按需调整 `--min-lexicon-papers`。
- **`docx_fix.py` 运行后原文件没变化**：脚本默认是 dry-run 预演模式，确认日志无误后加上 `--yes` 才会真正写盘。
- **`Failed to open ... as a valid .docx file`**：目标文件可能是空文件、损坏压缩包或旧版 `.doc`。请先在 Word/WPS 中另存为 `.docx` 后重试。
- **`docx_fix.py` 退出码为 `2`**：可能是参数缺漏（如未传 `--backup-dir` 或 `--preset` 不合法），也可能是写后结构或 XML 校验未通过。若已进入写盘阶段，直接用 `--backup-dir` 中的同名备份覆盖回滚。

### 刻意不做什么
- 不做 AI 概率打分，不承诺“把 AI 率降到 X%”。
- 不伪造文件来源。`docx_fix.py` 不提供伪造 `w:rsid`、回填 `TotalTime`、篡改时间戳或冒充 Word `Application` 的选项。容器清理只做符合事实的修正并移除模板缩略图。
- 不做无材料代写，仓库也不打包任何受版权保护的文献 PDF。

---

## 实测基准

基于确定性合成样本运行（`--repeats 5`，Windows / AMD64 / 20 核 / Python 3.13.9）。完整指标与范围边界见 [benchmarks/REPORT.md](benchmarks/REPORT.md)。

| 轨道 | 核心结果 | 耗时（中位数 / P95） |
|---|---|---|
| `paper-docx`（体检 → 修复 → 复检） | 自动修复闭环 **9/9 (100.0%)**；保护项误改 **0/12 (0.0%)**；`X` 级阻断检出 **4/4** | 995.16 ms / 1085.09 ms |
| `paper-language`（`lint_draft --json` + 合成词表） | 检出率 **23/23 (100.0%)**；豁免误报 **0/18 (0.0%)** | 123.68 ms / 154.37 ms |
| `diff_revisions --json --ignore-cite-nums` | 场景校验 **6/6 (100.0%)**（含 DOCX 噪声过滤） | 103.32 ms / 129.06 ms |
| 负向边界拦截 | **12/12 (100.0%)** 非零退出、无 `Traceback`、原文件 SHA-256 未变 | — |

复现命令：

```bash
python benchmarks/run_bench.py
```

非法 UTF-8 的 `.md` 文本采用容错替换（`errors='replace'`，退出码 `0`、无 `Traceback`、原文件未变）；非法 UTF-8 的 `--lexicon` JSON 返回退出码 `1`。

---

## 开发、测试与许可

```bash
pip install pytest PyMuPDF
python -m pytest tests -v
```

测试全部使用临时目录中动态生成的合成 `.docx`、PDF 与 Markdown 文件，无外部语料依赖。

- `skills/paper-language/references/guardrails.md` 中的通用文体人机频率基线与否证数据来自上游 `lieflat-less-ai-tone`（MIT），详见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。
- 本项目采用 [MIT License](LICENSE) 开源。
