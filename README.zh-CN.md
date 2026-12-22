# draftgauge（稿件标尺）

[English](README.md)

面向学术稿件的两把尺子：**基于本地文献库的学科语言标尺**，以及**确定性的 Word（`.docx`）呈现与容器工程标尺**。

全部检测脚本均为只读。任何写盘修改都强制要求 `--backup-dir` 先备份，默认只做 dry-run 预演，加 `--yes` 才真正写入，并在写完后自动核对引文域、结构标签、逐字 diff 与全包 XML 解析。

> 当前版本面向中文学术论文、综述与学位论文（国标 GB/T 与 `.docx` 投稿生态）。整体结构不绑死语种，后续方便扩展英文或 LaTeX 场景。

---

## 解决什么问题

- **通用写作提示词压平专业写法。** 不同学科的符号、引文习惯和论证方式差异很大，套一套通用词表很容易写得像外行。`draftgauge` 先帮你在本地找到同方向参考 PDF（不限文献管理器），选出 8–12 篇不同第一作者的论文，批扫硬惯例并提炼可复用的 `domain-profile.md`。
- **盲目“去 AI 味”把正常论文改坏。** 不少降 AI 提示词会强行制造句长参差、拆段调节奏或删掉“可能”“通常”等限定词。`skills/paper-language` 用实测禁令层拦住这类伪规则，同时补齐审稿人高发扣分项（如“首次/唯一/均未”排他断言）与证据溯源检查。
- **大模型看不见 `.docx` 压缩包里的工程隐患。** 脚本或 AI 处理过的 Word 稿件常见 Unicode 伪上下标（`m³`、`min⁻¹`）、键盘打不出的同形异码（`∶`、`−`、`⌀`）、中英字体混杂、ECMA-376 XML 子元素乱序，以及残留的模板缩略图与批注隐私。`docx_audit.py` 与 `docx_fix.py` 在不碰坏引文域的前提下做确定性体检与修复。

---

## 安装与常用流程

需要 Python 3.9+。

```bash
git clone https://github.com/HbS66-pro/draftgauge.git
cd draftgauge
pip install python-docx lxml

# 可选：运行本地 PDF 发现与语料批扫需要（二选一）
pip install PyMuPDF
# 或：pip install pypdf

# 可选：更精准的中文领域词表与疑造词抽取（未安装时自动回退内置纯 Python n-gram）
pip install jieba
```

作为 Agent Skill 使用（适用于任何读取 `SKILL.md` 的 Agent）：将 `skills/paper-language/` 和/或 `skills/paper-docx/` 复制或链接到对应 Agent 的 skills 目录即可。

### 流程一：从本地参考 PDF 建立学科语言基线

```bash
# 1. 只读探测工作区、常见文献管理器和下载目录里的 PDF
python scripts/discover_pdfs.py --auto

# 2. 体检选定目录并挑出 10 篇不同第一作者的精读样本
python scripts/discover_pdfs.py /path/to/papers --select 10 --exclude-pattern "草稿|draft" --json --out candidates.json

# 3. 对有效中文文献库批量统计学科硬惯例并产出领域词表（domain_lexicon.json）与句长基线
python scripts/corpus_stats.py --file-list candidates.json --out corpus_stats.md --lexicon-out domain_lexicon.json

# 4. 对初稿或修改稿做只读机械体检（支持 .md / .txt / .docx；自动发现同目录 domain_lexicon.json）
python scripts/lint_draft.py draft.md --profile domain-profile.md --lexicon domain_lexicon.json --out lint_report.md
```

### 流程二：投稿前对 `.docx` 稿件做体检与安全修复

```bash
# 1. 一次产出编码、排版、体例与容器元数据全检报告（只读）
python scripts/docx_audit.py manuscript.docx --out audit_report.txt

# 2. 预览编码规范化（默认 dry-run，不写盘）
python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_enc --fix-encoding

# 3. 确认后写入（编码 + 期刊手稿预设 P1，自动备份并跑四项校验）
python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_fmt \
    --preset p1 --fix-encoding --body --headings --captions --page-number --yes

# 4. 容器层事实清理（删程序库自述与模板缩略图，填入真实作者名）
python scripts/docx_fix.py manuscript.docx --backup-dir ./bak_prov \
    --fix-provenance --author "作者姓名" --yes
```

---

## 模块与脚本总览

| 组件 | 读什么 | 改什么 | 职责 |
|---|---|---|---|
| `scripts/discover_pdfs.py` | 本地目录；Zotero sqlite 只读副本；EndNote / NoteExpress / 知网研学 / Mendeley 与下载目录 | 不改原文件（仅 `--out` 输出清单） | 定位本地 PDF，跳过扫描件与超长学位/教材，提醒排除自稿，按不同第一作者推荐精读样本 |
| `scripts/corpus_stats.py` | 本地 PDF 目录或 `--file-list` 清单 | 不改原文件（仅 `--out` / `--lexicon-out` 输出） | 批量统计数值变化写法、引文挂载比例、直径/范围符号、单位空格、正文冒号/汉字斜杠/`亦` 基线、一级标题、限定词密度，以及 **DF≥3 领域词表/搭配（可选 `jieba`）与正文单句长度 P50–P98 基线** |
| `scripts/lint_draft.py` | `.md`、`.txt` 或 `.docx` 草稿（可选 `domain-profile.md` / `domain_lexicon.json`） | 不改原文件（仅 `--out` 输出报告） | 只读草稿体检：数值箭头、伪上下标/异体符、排他断言、百分点口径预警、黑话/元写作泄漏、压缩包括号、汉字斜杠、叙述冒号、`亦` 频率、中西文/数字手动空格，以及 **语料零/极低频疑似直译或生造词（≥20 篇启用）、AI 压缩包句式、因果主干断裂、裸放英文术语与 P95+ 极端过载长句** |
| `scripts/docx_audit.py` | 单个 `.docx` 或目录 | 不改原文件（仅 `--out` 输出报告） | 只读体检包结构、ECMA-376 顺序、编码符号、排版统一性、体例提示（含中西文/数字手动空格）与 F1–F4 容器元数据 |
| `scripts/docx_fix.py` | 目标 `.docx` | 写备份与 `fix_log.txt`；仅加 `--yes` 时改写目标 `.docx` | 伪上下标转真 `vertAlign`、同形异码归一化、安全清理中西文/数字手动空格（`--fix-cjk-spacing`，保留单位与千位空格）、P1/P2 排版统一、XML 顺序重排与事实级元数据清理 |
| `skills/paper-language/` | `SKILL.md` 与 `references/` | 在用户论文目录生成 `domain-profile.md` | 编排跨作者语料提炼、Claim-Evidence Map 证据起草、审稿清单与实测禁令护栏 |
| `skills/paper-docx/` | `SKILL.md` 与 `references/` | 经用户确认后调用 `docx_fix.py` | 五步 Word 交付流程（问预设 → 扫 → 定 → 备份改 → 验） |

---

## 工作机制与边界

### PDF 查找与跨作者选样
- **探测顺序**：`--auto` 先扫当前工作区（深度 ≤ 4），再只读检查 Zotero、EndNote（`*.Data/PDF`）、NoteExpress、知网研学、Mendeley 默认路径，以及下载/桌面下 PDF ≥ 3 篇的子目录。读 Zotero 数据库前会先拷贝到临时目录以只读模式打开，不锁客户端。
- **过滤口径**：总字符 < 300 或页均 < 80 字符判为纯扫描件跳过。默认 `--max-pages 30` 以排除学位论文和整本教材；需要纳入学位论文时显式传 `--max-pages 120`。
- **作者识别与预警**：依次结合知网后缀（`题名_作者.pdf`）、Zotero 命名（`作者 - 年份 - 题名.pdf`）、首页作者行和 PDF 元数据抽取第一作者。若识别到的不同第一作者少于 6 位，脚本会输出样本偏薄警告。

### DOCX 处理原则与自动化接口
- **域隔离**：编码扫描与替换跳过 `w:instrText`（兼容 Zotero、EndNote、NoteExpress 与 Word 原生域），不误报也不破坏域内元数据；`--refs` 补字体时会对域内可见文献文字一并处理。
- **结构 run 保护**：拆分 run 处理上下标时保留 `w:tab`、`w:br`、`w:cr`、`w:sym`、`w:drawing`，绝不按“无 `w:t`”删空 run。
- **ECMA-376 合规**：每次写盘后自动按 ECMA-376 Part 1 顺序稳定重排全部 XML 部件的 `w:pPr` 与 `w:rPr` 子元素。
- **脚本接口**：`discover_pdfs.py`、`corpus_stats.py`、`lint_draft.py`、`docx_audit.py` 均支持 `--json` 与 `--out`。退出码约定：`0` 正常、`1` 输入或依赖错误、`2` 为 `docx_fix.py` 写后校验异常（直接用 `--backup-dir` 里的备份回滚）。

### 刻意不做什么
- **不做 AI 概率打分，不承诺“把 AI 率降到 X%”。**
- **绝不伪造文件来源。** `docx_fix.py` 不提供伪造 `w:rsid`、回填 `TotalTime`、篡改时间戳或冒充 Word `Application` 的选项；容器清理只做符合事实的修正并移除模板残留。
- **不做无材料代写，仓库不打包任何受版权保护的文献 PDF。**

---

## 开发、测试与许可

```bash
pip install pytest PyMuPDF
pytest tests -v
```

测试全部使用临时目录动态生成的合成 `.docx` 与 PDF，无外部语料依赖。

- `skills/paper-language/references/guardrails.md` 中的通用文体人机频率基线与否证数据来自上游 `lieflat-less-ai-tone`（MIT），详见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。
- 本项目采用 [MIT License](LICENSE) 开源。
