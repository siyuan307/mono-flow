# Mono Flow

[English documentation](README.en.md)

Mono Flow 是一个遵循 [Agent Skills 开放标准](https://agentskills.io/specification) 的黑白线框流程图 Skill。它把自然语言流程整理为统一的 `flow.spec.json`，再生成可编辑的 PPTX 或 Mermaid、D2、PlantUML、Graphviz DOT 源码。

Skill 本身不绑定 Qoder。任何能够读取 `SKILL.md` 的 Agent 都可以使用；Qoder、Claude Code、Codex 等客户端只需把它放到各自的 Skill 目录。

**当前版本：v1.1.0**

## 作者

| 作者 | 邮箱 | 说明 |
|---|---|---|
| **Siyuan Zhao** | 1744929915@qq.com | 主要作者，Qoder 发布账户，GitHub：[@siyuan307](https://github.com/siyuan307) |
| **Haiming Li** | lihaiminglanlan@outlook.com | 共同作者 |
| **Sheng Ni** | nisheng@gmanboo.org.cn | 共同作者 |

## 主要能力

- 仅使用黑色、白色和中性灰。
- 支持 TB 与 LR 两种布局。
- 支持开始/结束、输入/输出、处理、判断、文档和子过程节点。
- 普通同源分支共享主干；判断分支从不同顶点出发。
- 正交连线、垂直进入目标边界、分支标签靠近来源。
- 文本感知尺寸、菱形安全区、障碍避让和自动质量门禁。
- 支持右侧共享退回主干：二元决策保持直下，附加正向分支全部靠左并共享汇聚主干，驳回分支汇入右侧总线。
- TB 侧向进入优先使用单弯 L 形路由：先垂直向下，再水平进入目标边界，避免多余折弯。
- 支持同一决策的条件分支共享出口与主干，并在分叉拐角标注分支条件。
- 支持右侧返回节点、左侧节点、中心对齐与水平偏移等显式布局约束。
- 使用 `python-pptx` 生成原生可编辑形状与连续自由折线，而不是粘贴整页截图。
- 支持不依赖 PowerPoint 的独立导出：`flow-to-image.py` 直接生成 SVG，并用无头浏览器导出 PNG/PDF。
- 支持输出 Mermaid、D2、PlantUML 和 Graphviz DOT 源码。

## v1.1.0 更新

- **退回分支汇入右侧主干**：多个审批节点退回同一个处理节点时，统一汇入右侧一条垂直总线，图中只保留一个退回节点。
- **多路条件分支共用主干**：同一判断引出的多个条件分支从同一出口出发、共用一段主干后再分开，条件文字标在分叉拐角。
- **主干居中等距**：流程主体节点中心对齐、纵向间距均匀；中间过挤时自动拉长主干。
- **可指定分支端口**：可明确指定分支从菱形的哪个顶点引出、进入目标节点的哪条边，避免分支箭头重叠。
- **独立导出**：新增 `scripts/flow-to-image.py`，直接生成 SVG、PNG、PDF，不依赖 PowerPoint。
- **修复**：箭头从节点下沿出发时会先向上回折一小段的问题。

## 真实输出

### 垂直布局（TB）

![Vertical complex flow](assets/examples/complex-flow-tb.png)

### 水平布局（LR）

![Horizontal complex flow](assets/examples/complex-flow-lr.png)

### 企业采购申请审批流程

![Enterprise procurement approval flow](assets/examples/enterprise-procurement-main-flow.svg)

## 运行依赖

- **Node.js 18+**：校验 `flow.spec.json`，生成 Mermaid/D2/PlantUML/DOT。
- **Python 3.10+**：生成 PPTX。
- Python 包：
  - `Pillow`
  - `python-pptx`
- 一套支持中文的字体，例如 Microsoft YaHei、PingFang SC、Noto Sans CJK SC 或 Source Han Sans SC。

```bash
python -m pip install -r requirements.txt
```

PNG/PDF 的最终栅格化或矢量渲染取决于所选渲染器；PPTX 预览导出可在安装 PowerPoint 的 Windows/macOS 环境中完成。

## 安装

### Claude Code

个人级安装，跨项目可用：

```bash
git clone https://github.com/siyuan307/mono-flow.git ~/.claude/skills/mono-flow
```

项目级安装：

```bash
git clone https://github.com/siyuan307/mono-flow.git .claude/skills/mono-flow
```

安装后重启 Claude Code，或在新会话中输入 `/mono-flow`。

### Codex 与其他 Agent Skills 客户端

```bash
git clone https://github.com/siyuan307/mono-flow.git ~/.agents/skills/mono-flow
```

### Qoder

推荐在 Qoder 中打开 **扩展 → 技能 → 上传 Skill**，选择发布 ZIP。也可以把仓库克隆到当前客户端实际使用的 Skill 目录，例如 `~/.qoder/skills/mono-flow` 或 Qoder CN 的 `~/.qoder-cn/skills/mono-flow`。

### 通用安装器

支持 Vercel `skills` CLI 的环境也可以直接安装：

```bash
npx skills add siyuan307/mono-flow
```

安装后确认客户端能够列出 `mono-flow`，再运行一个小任务验证。

## 使用

直接描述任务即可，例如：

> 使用 mono-flow，把“输入数据 → 质量检查 → 是否合格？是则训练，否则清洗并重新检查”画成黑白线框图，输出可编辑 PPTX。

> 用 mono-flow 生成这张流程图的 LR 版本，并同时给出 Mermaid 源码。

Skill 会先编写或读取 `flow.spec.json`，校验通过后再生成目标格式。

## 目录结构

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

## 开发与测试

```bash
node --test tests/flow-tool.test.mjs
python -m unittest discover -s tests -p "test_*.py"
node scripts/flow-tool.mjs validate assets/flow.spec.json
python scripts/flow-to-pptx.py assets/flow.spec.json output.pptx
```

## Qoder 市场发布包

Qoder 要求 ZIP 根目录直接包含 `SKILL.md`，包大小不超过 20 MB。发布前应确认：

- `SKILL.md` frontmatter 合法，`name` 为 `mono-flow`。
- 所有相对路径资源存在。
- 不含 `.env`、凭据、缓存或 `node_modules`。
- 自测报告、图标和 16:9 展示图与发布版本一致。

## 许可证

本项目使用 [MIT License](LICENSE)。
