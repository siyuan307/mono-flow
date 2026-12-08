---
name: mono-flow
description: 生成规范、稳定、可编辑的黑白线框流程图。用于“画黑白线框图”“生成可编辑 PPT 流程图”“论文方法/技术路线图”“把流程整理成 Mermaid/D2/PlantUML/Graphviz”等请求；不用于彩色信息图、手绘风或 UI 线框原型。
---

# Mono Flow

## Overview

把自然语言流程、方法描述或系统步骤整理为统一的 `flow.spec.json`，再输出黑白线框流程图源码或原生可编辑 PPTX。核心是统一语义、统一设计规范、文本感知排版、障碍避让路由和自动质量门禁，不绑定单一渲染器。

## Real Output Examples

The bundled PNGs are actual outputs from the complex image-fusion flow used to validate the router.

### Vertical (TB)

![Vertical complex flow](assets/examples/complex-flow-tb.png)

### Horizontal (LR)

![Horizontal complex flow](assets/examples/complex-flow-lr.png)

These examples demonstrate shared trunks, distinct decision vertices, source-near branch labels, orthogonal routing, and perpendicular target entries.

## Trigger Boundaries

Use this skill when the user asks for:

- 黑白线框流程图、规范流程图、论文方法图、技术路线图。
- 可编辑 PPT 流程图，要求方框、菱形、连接线可在 PowerPoint 中修改。
- 将流程文本转换为 Mermaid、D2、PlantUML 或 Graphviz DOT。
- 对已有流程图做黑白化、规范化、结构校验或布局重构。

Do not use this skill for:

- 彩色信息图、营销插画、手绘风白板、UI 线框原型。
- Merely decorative diagrams without explicit process semantics.

## Style Contract

- Palette: only `#000000`, `#ffffff`, and neutral grays.
- Nodes: white fill, black 1.4 pt border, square corners except terminators.
- Edges: black 1.2–1.4 pt solid lines with a single arrowhead; dashed only for optional or feedback paths.
- Text: black, left-aligned in titles, centered in nodes, maximum two lines per node.
- Layout: one dominant direction (`TB` or `LR`), consistent spacing, orthogonal routes.
- Each edge is one continuous open polyline; its final segment must be perpendicular to the target boundary.
- In TB layout, when an edge enters a target's left or right boundary from above and a clear L-shaped path exists, use one bend: vertical departure, then horizontal entry. Do not add an extra vertical segment after the horizontal turn; converging edges may share the final horizontal trunk.
- Use `layout.rightSideNodes`, `layout.leftOf`, `layout.alignCenterX`, `layout.alignCenterY`, `layout.offsetX`, and `layout.offsetY` for explicit side placement and document alignment. The first node in an alignment group is the reference. Use `layout.decisionPorts` to force specific decision edges to leave from `top`, `right`, `bottom`, or `left`, and `layout.targetPorts` to choose the target boundary. Use `layout.spine` to center main-axis blocks on one column and space them evenly, growing the trunk when blocks would crowd. Keep same-row connectors horizontal and same-column connectors vertical.
- Different edges may share segments or cross when needed; overlap and crossing are not layout errors.
- Non-decision outgoing edges from the same source share one source port and one trunk segment, then separate at a common fork point.
- Decision outgoing edges normally start from distinct vertices; choose each source vertex to match the target side and approach direction.
- When `layout.sharedBranches` groups conditional edges from one decision, let them share one source vertex and trunk, split at their target lanes, and place each condition label at its fork corner.
- Incoming edges to the same target merge at a common point when they use the same target side; edges from different relative directions use different target sides.
- A decision's main forward child is center-aligned with the decision so the main trunk descends without a bend.
- When `layout.rightReturnBus` is enabled in TB layout, keep one shared return node on the right. Keep binary decisions straight: the main positive branch exits the bottom vertex and enters the next node from the top. Only when the right vertex is occupied by a return-bus edge and the same decision has another forward branch, route that additional branch through a left recess. Stack secondary forward branches on the left to keep the right bus clear; converging outputs share the final target trunk. Route reject branches from the right vertex into the shared right-side bus.
- Ordinary multi-way adjacent forks enter the target top edge in TB layout or the left edge in LR layout.
- In LR layout, a decision's positive skip branch routes below for process/subprocess targets and above for data/document/terminator targets.
- Target ports follow relative position: enter the left side from the right, the right side from the left, and the top side from below.
- Place branch labels closer to the source vertex than to the target port, especially for decision branches.
- Forbidden: gradients, shadows, clipart, colored icons, 3D effects, glowing lines, decorative backgrounds.

Read `references/design-system.md` before finalizing layout.

## Workflow

1. Identify the purpose, audience, dominant direction, and required deliverables.
2. Extract atomic nodes and explicit edges from the user's material.
3. Write a canonical `flow.spec.json` using `assets/flow.spec.json` as the starting point.
4. Run validation and fix every error. Review warnings intentionally.
5. Choose a renderer from `references/renderer-selection.md`.
6. Render editable source and, when requested, a native PPTX.
7. Run the quality gates below and report exactly what was produced.

## Canonical Spec

Use `references/flow-spec.md` for the schema. The source of truth is always `flow.spec.json`; Mermaid, D2, PlantUML, DOT, SVG, PNG, PDF, and PPTX are derived outputs.

Optional root field `layout.rightReturnBus` accepts `{ "target": "node_id", "edgeIds": ["reject_edge_id"] }` for TB diagrams with a shared right-side return node. Optional `layout.sharedBranches` accepts `{ "source": "decision_id", "edgeIds": ["branch_edge_id"], "side": "left" }` for conditional branches that share one exit and trunk. See `references/flow-spec.md`.

Minimum node types:

- `process`: operation or transformation.
- `decision`: yes/no or multi-way branch.
- `terminator`: start or end.
- `data`: input or output data.
- `document`: document artifact.
- `subprocess`: predefined or nested process.

## Commands

Run from the Skill directory or use absolute paths.

```bash
node scripts/flow-tool.mjs validate path/to/flow.json
node scripts/flow-tool.mjs render path/to/flow.json --format mermaid --output flow.mmd
node scripts/flow-tool.mjs render path/to/flow.json --format d2 --output flow.d2
node scripts/flow-tool.mjs render path/to/flow.json --format plantuml --output flow.puml
node scripts/flow-tool.mjs render path/to/flow.json --format dot --output flow.dot
python scripts/flow-to-pptx.py path/to/flow.json flow.pptx
python scripts/flow-to-image.py path/to/flow.json flow.svg
python scripts/flow-to-image.py path/to/flow.json flow.png --scale 2
python scripts/flow-to-image.py path/to/flow.json flow.pdf
```

`flow-to-image.py` reuses the same layout engine and quality gate, writes SVG directly, and rasterises PNG/PDF with a headless browser. It never opens PowerPoint.

The PPTX adapter uses `python-pptx` and creates native editable shapes and connectors. It does not paste a rendered image into the slide. On Windows, if `node` is not on PATH, locate the installed portable `node.exe` and use its absolute path rather than skipping validation.

For SVG, PNG, or PDF, use the selected renderer CLI after source generation, or run `scripts/flow-to-image.py` for a standalone export that does not depend on PowerPoint. If the renderer is unavailable, deliver the editable source and state clearly that bitmap/vector rendering was not performed.

## Quality Gates

Before reporting completion, verify:

- `flow-tool.mjs validate` returns `ok: true`.
- No dangling edges, duplicate IDs, missing labels, or invalid node types remain.
- Cycles and unreachable nodes are either fixed or explicitly intentional.
- All labels are concise and fit within two lines.
- The diagram uses only black, white, and neutral gray.
- Title and node text fit their containers; decision diamonds use a measured safe area.
- No node overlaps, route-through-node collisions, non-perpendicular arrow entries, label collisions, diagonal segments, disconnected routes, or out-of-bounds objects remain.
- Route overlap and route crossing are allowed and reported as soft diagnostics.
- Every route is one continuous open freeform polyline with a single terminal arrowhead.
- PPTX contains native auto shapes and line connectors, not a single full-slide image.
- Editable source is delivered alongside rendered output.
- The final report distinguishes generated source from actually rendered files.

## Resources

- `assets/flow.spec.json`: canonical input template and IRSTD-themed example.
- `assets/examples/complex-flow-tb.png`: real vertical complex-flow output.
- `assets/examples/complex-flow-lr.png`: real horizontal complex-flow output.
- `references/design-system.md`: black-and-white visual grammar and PPT rules.
- `references/flow-spec.md`: JSON schema, fields, and validation behavior.
- `references/renderer-selection.md`: distilled strengths of Mermaid, D2, draw.io, PlantUML, Graphviz, and Excalidraw.
- `references/examples.md`: method flow, decision flow, and system pipeline examples.
- `scripts/flow-tool.mjs`: validation and Mermaid/D2/PlantUML/DOT generation.
- `scripts/flow-to-pptx.py`: native editable PPTX generation.
- `scripts/flow-to-image.py`: standalone SVG writer with headless-browser PNG/PDF export.
- `assets/examples/enterprise-procurement-main-flow.svg`: real enterprise procurement approval output.
