# Mono Flow

[中文文档](README.md)

Mono Flow is a black-and-white wireframe flowchart Skill that follows the [Agent Skills open standard](https://agentskills.io/specification). It turns natural-language processes into a canonical `flow.spec.json`, then generates an editable PPTX or Mermaid, D2, PlantUML and Graphviz DOT source.

The Skill is not bound to Qoder. Any agent that can read `SKILL.md` can use it; Qoder, Claude Code, Codex and other clients only need to place it in their own Skill directory.

**Current version: v1.1.0**

## Authors

| Author | Email | Notes |
|---|---|---|
| **Siyuan Zhao** | 1744929915@qq.com | Lead author, Qoder publishing account, GitHub: [@siyuan307](https://github.com/siyuan307) |
| **Haiming Li** | lihaiminglanlan@outlook.com | Co-author |
| **Sheng Ni** | nisheng@gmanboo.org.cn | Co-author |

## Capabilities

- Black, white and neutral gray only.
- Both `TB` and `LR` layouts.
- Start/end, input/output, process, decision, document and subprocess nodes.
- Ordinary same-source branches share a trunk; decision branches leave from distinct vertices.
- Orthogonal routes, perpendicular target entries, branch labels near the source.
- Text-aware sizing, decision safe areas, obstacle avoidance and an automatic quality gate.
- Shared right-side return bus: binary decisions stay straight down, additional forward branches stack on the left and share a converging trunk, rejection branches merge into the right bus.
- TB side entries prefer a single-bend L route: vertical departure, then horizontal entry into the target boundary.
- Conditional branches from one decision share one exit and trunk, with condition labels at the fork corners.
- Explicit layout hints for right-side return nodes, left-side nodes, centre alignment and offsets.
- Native editable shapes and continuous freeform polylines via `python-pptx`, not a pasted full-slide screenshot.
- Standalone export without PowerPoint: `flow-to-image.py` writes SVG directly and rasterises PNG/PDF with a headless browser.
- Mermaid, D2, PlantUML and Graphviz DOT source output.

## What's New in v1.1.0

- **Rejection branches merge into a right-side bus**: when several approval nodes reject into the same handler, they now share one vertical bus on the right and the diagram keeps a single return node.
- **Multi-way conditional branches share a trunk**: branches leaving the same decision now start from one exit, share a trunk and split afterwards, with condition text at the fork corners.
- **Centred, evenly spaced main axis**: main-flow nodes are centre-aligned and vertically distributed evenly; the trunk grows automatically when the middle gets crowded.
- **Explicit branch ports**: you can pin which diamond vertex a branch leaves from and which target boundary it enters, so branch arrows stop overlapping.
- **Standalone export**: the new `scripts/flow-to-image.py` produces SVG, PNG and PDF without PowerPoint.
- **Fix**: arrows leaving a node's bottom edge no longer fold back upward for a short segment.

## Real Output

### Vertical (TB)

![Vertical complex flow](assets/examples/complex-flow-tb.png)

### Horizontal (LR)

![Horizontal complex flow](assets/examples/complex-flow-lr.png)

### Enterprise Procurement Approval Flow

![Enterprise procurement approval flow](assets/examples/enterprise-procurement-main-flow.svg)

## Requirements

- **Node.js 18+**: validates `flow.spec.json` and generates Mermaid/D2/PlantUML/DOT.
- **Python 3.10+**: generates PPTX.
- Python packages:
  - `Pillow`
  - `python-pptx`
- A Chinese-capable font such as Microsoft YaHei, PingFang SC, Noto Sans CJK SC or Source Han Sans SC.

```bash
python -m pip install -r requirements.txt
```

Final PNG/PDF rasterisation or vector rendering depends on the selected renderer; PPTX preview export can be done on Windows/macOS with PowerPoint installed.

## Installation

### Claude Code

Personal install, available across projects:

```bash
git clone https://github.com/siyuan307/mono-flow.git ~/.claude/skills/mono-flow
```

Project install:

```bash
git clone https://github.com/siyuan307/mono-flow.git .claude/skills/mono-flow
```

Restart Claude Code after installing, or type `/mono-flow` in a new session.

### Codex and other Agent Skills clients

```bash
git clone https://github.com/siyuan307/mono-flow.git ~/.agents/skills/mono-flow
```

### Qoder

Open **Extensions → Skills → Upload Skill** in Qoder and select the release ZIP. You can also clone the repository into the Skill directory your client actually uses, for example `~/.qoder/skills/mono-flow` or `~/.qoder-cn/skills/mono-flow` for Qoder CN.

### Generic installer

Environments that support the Vercel `skills` CLI can install directly:

```bash
npx skills add siyuan307/mono-flow
```

After installing, confirm the client lists `mono-flow`, then run a small task to verify.

## Usage

Just describe the task:

> Use mono-flow to draw "input data → quality check → qualified? train if yes, otherwise clean and re-check" as a black-and-white wireframe, output an editable PPTX.

> Use mono-flow to generate the LR version of this flowchart and also give me the Mermaid source.

The Skill writes or reads `flow.spec.json` first, then generates the target format after validation passes.

## Directory Structure

```text
mono-flow/
├── SKILL.md
├── README.md
├── README.en.md
├── AUTHORS.md
├── LICENSE
├── requirements.txt
├── assets/
│   ├── flow.spec.json
│   ├── icon.svg
│   └── examples/
├── references/
├── scripts/
└── tests/
```

## Development and Testing

```bash
node --test tests/flow-tool.test.mjs
python -m unittest discover -s tests -p "test_*.py"
node scripts/flow-tool.mjs validate assets/flow.spec.json
python scripts/flow-to-pptx.py assets/flow.spec.json output.pptx
```

## Qoder Marketplace Package

Qoder requires the ZIP root to contain `SKILL.md` directly, and the package must not exceed 20 MB. Before publishing, confirm:

- `SKILL.md` frontmatter is valid and `name` is `mono-flow`.
- All relative-path resources exist.
- No `.env`, credentials, caches or `node_modules`.
- The self-test report, icon and 16:9 showcase images match the release version.

## License

This project uses the [MIT License](LICENSE).
