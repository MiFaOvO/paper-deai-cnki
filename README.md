# paper-deai-cnki

> 中文学术论文去 AI 味、去除 AI 痕迹与降 AIGC 精修 Skill（适配知网/维普新版）：支持标红段定点改写、本地离线 `.docx` 体检、数值/角标硬锁死与隐形字符/元数据清洗

适配知网、维普 2025–2026 新版语义查重与篇章级 AIGC 检测机制，适用于本科与硕博各学科中文毕业论文、开题报告及研究报告。所有体检与清洗脚本均在**本地离线运行**，不上传任何论文原文。

---

## 核心特性

- **十六类 AI 写作特征体检（A1–A16）**：在传统表层句式（动宾+了、多层定语堆叠、长并列、对举句式、段首套话、同构句群）之外，补齐 45+ 隐性大模型高频词清零、深层结构拦截（理论依据式起笔、模板问题引入、泛化拔高结尾、模糊归因）以及新版知网重点审查的**表格文字与模板化图表解读**。
- **废除过时“二次降 AI 套壳”**：明确禁用“对……进行 / 将……予以 / 围绕……展开”与“在此基础上 / 具体来看 / 与之相对”等容易触发二次改写惩罚的套话，拒绝无脑同义词替换，主张按“现象/数据 -> 成因 -> 指标印证”重构逻辑并拉大句长起伏（Burstiness CV >= 0.35）。
- **三种工作模式 + 分轮 SOP**：支持全篇体检重构（模式 A）、**按知网/维普初检标红段落定点精修（模式 B，绿色低风险段一字不动）**、仅体检不改稿（模式 C）。
- **硬核离线校验脚本（`scripts/audit_docx.py`）**：
  - `audit`：输出分章节字数、句长变异系数（CV）、A1–A16 命中统计、近三年参考文献年代占比、Word 属性元数据提示及高风险段落 TOP 榜（支持 `.docx` / `.md` / `.txt`，无 `python-docx` 时自动降级内置 XML 解析）。
  - `compare`：改前/改后硬锁死比对——强制核对**字数保量率 >= 92%**、关键统计数值 100% 保留、引用角标 `[n]` 与公式编号 `(m-n)` 零错位。
  - `scrub`：安全清理 `.docx` 正文与表格内的零宽空格（ZWSP 等）/软连字符，并清空异常生成工具文档属性元数据（如 `python-docx` 默认注释）。

---

## 目录结构

```text
paper-deai-cnki/
├── SKILL.md                           # Agent 主协议（Antigravity / Claude Code / Cursor / Codex 通用）
├── README.md                          # 使用说明
├── LICENSE                            # MIT 开源协议
├── .gitignore                         # 屏蔽 .docx/.pdf/.xlsx/体检报告，防误提交论文原稿
├── references/
│   ├── rewrite-examples.md            # 覆盖工学、经管、人文社科、图表解读、综述、结语的正反改写对照库
│   └── cnki-2026-checklist.md         # 知网新版检测应对清单 + 网页端大模型可直接复制的独立提示词包
└── scripts/
    └── audit_docx.py                  # 本地离线体检 / 硬锁死比对 / 隐形字符与元数据清洗脚本
```

---

## 快速安装与使用

### 方式一：安装到 AI Agent 工具（推荐）

将仓库克隆到对应工具的 `skills/` 目录即可自动加载：

```bash
# Antigravity（全局生效）
git clone https://github.com/MiFaOvO/paper-deai-cnki.git ~/.gemini/config/skills/paper-deai-cnki

# Claude Code（全局生效）
git clone https://github.com/MiFaOvO/paper-deai-cnki.git ~/.claude/skills/paper-deai-cnki

# 或放入当前项目目录（如 .agents/skills/paper-deai-cnki）
git clone https://github.com/MiFaOvO/paper-deai-cnki.git .agents/skills/paper-deai-cnki
```

安装后直接在对话中下达指令即可触发，例如：
- “用 `paper-deai-cnki` 先体检一下这篇 `.docx` 论文，先别改正文。”
- “这是知网初检标红的三段文字，按 `paper-deai-cnki` 模式 B 定点精修，其他段落不要动。”

### 方式二：仅使用网页版大模型（零安装）

1. 打开仓库中的 [`references/cnki-2026-checklist.md`](./references/cnki-2026-checklist.md)，复制第三节的**独立提示词包**，或直接下载 `SKILL.md` 与 `references/rewrite-examples.md` 作为附件上传至 DeepSeek / Kimi / ChatGPT / 豆包等网页端对话。
2. 建议每次粘贴 500–1200 字分段精修（若有初检报告则只贴标红段落）。

### 方式三：本地命令行离线体检与校验（Python 3.8+）

> 读取 `.docx` 默认零外部依赖（内置 XML 解析兜底）；执行 `scrub` 写回 `.docx` 需先安装 `pip install python-docx`。

```bash
# 1. 全文体检并导出 Markdown 报告（所有分析纯本地离线完成）
python scripts/audit_docx.py audit your_paper.docx --out-md audit_report.md

# 2. 改前 / 改后硬校验（校验字数保量 >= 92%、数值零篡改、角标与公式编号一致）
python scripts/audit_docx.py compare original.docx revised.docx --min-ratio 0.92

# 3. 交付前清洗隐形字符与 Word 属性元数据
python scripts/audit_docx.py scrub revised.docx final_clean.docx
```

---

## 合理使用声明

本工具仅用于**中文学术论文的书面语体规范化、消除大模型机械表达、校对引用与数据一致性以及清理排版隐形字符**，严禁用于论文代写、捏造实验/调研数据或篡改真实研究结论。建议在写作过程中完整留存原始实验数据、问卷记录与修改底稿，以备学校与导师复核。

## License

[MIT License](./LICENSE)
