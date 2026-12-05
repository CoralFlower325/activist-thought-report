# activist-thought-report

面向高校/青年入党积极分子的季度**思想汇报撰写与 Word 排版 Agent Skill**。

基于多份真实季度思想汇报蒸馏而成，覆盖**近期理论学习、个人学习生活、近期个人感悟（影视/读书或内心反思）、时政热点结合、自我剖析与展望**全流程，并内置无模板 `.docx` 自动排版导出与静态质量检查脚本。

## 核心特点

- **规范结构与每段升华**：拒绝生硬的“一、二、三、”加粗公文模板，严格遵循 `思想汇报` + `敬爱的党组织：` + 第 1 段规范总起 + 第 2 段优先理论学习 + 现实生活与感悟 + 时政科技 + 不足展望 + `恳请党组织在实践中考验我！`，且各主体段末尾均自然升华到党性修养与入党标准。
- **实时时政与时间线核验**：引导 Agent 联网核实近 3 个月真实权威时政事件与最新中央会议精神；跨季度多篇撰写时严格校对各自落款日期对应的年级阶段与时政窗口，避免错位与撞题。
- **去 AI 味、双口径字数实测**：总结了影视/书籍观后感升华法与个人/集体真实内心矛盾剖析法，脚本同时统计总字符与**纯汉字数**，并自动拦截常见 AI 套话词、标点混用及漏句号等问题。
- **双模式导出标准 Word（`.docx`）**：
  - **完整提交模式**：含 `此致 / 敬礼！ / 汇报人 / 日期`；
  - **手写抄录底稿模式**（`--no-signature`）：止于结尾敬语，便于照抄至手写思想汇报稿纸。
  - 严格空白生成：A4、四边 `2.54 cm` 页边距、无页眉页脚页码、中文宋体 + 英文/数字 Times New Roman、全文纯黑（`#000000`）、首行缩进 2 字符、1.5 倍行距。

## 安装方式

### 方式一：通过 `skills` CLI 安装

```bash
npx skills add CoralFlower325/activist-thought-report
```

### 方式二：手动克隆到全局 Skills 目录

```bash
git clone https://github.com/CoralFlower325/activist-thought-report.git ~/.agents/skills/activist-thought-report
```

### 脚本依赖（如需导出 `.docx`）

```bash
pip install python-docx
```

## 目录结构

```text
activist-thought-report/
├── SKILL.md                        # 主技能说明与 5 步工作流
├── references/
│   ├── modules-and-style.md        # 四大内容模块写法、选题池与去 AI 味规范
│   └── formatting-spec.md          # 文本结构、双模式与 Word 排版参数规范
├── scripts/
│   └── generate_docx.py            # 无模板 Word (.docx) 生成与静态 Lint 脚本
├── LICENSE
└── README.md
```

## 脚本单独用法

```bash
# 完整提交版（自动识别草稿中的汇报人与日期，也可通过参数覆盖）
python scripts/generate_docx.py \
  --input draft.txt \
  --output "思想汇报.docx" \
  --author "姓名" \
  --date "2026年12月4日"

# 手写抄录底稿版（不含此致、敬礼与落款）
python scripts/generate_docx.py \
  --input draft.txt \
  --output "思想汇报_底稿.docx" \
  --no-signature

# 切换正文为小四号字体（默认 10.5pt 五号）
python scripts/generate_docx.py \
  --input draft.txt \
  --output "思想汇报.docx" \
  --font-size 12

# 按纯汉字口径校验自定义字数（如“1200 字，不得少于 1100”）
python scripts/generate_docx.py \
  --input draft.txt \
  --output "思想汇报.docx" \
  --count-mode han \
  --min-chars 1100 \
  --max-chars 1350
```

## License

MIT
