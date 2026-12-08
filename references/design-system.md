# Black-and-White Flow Design System

## Visual Tokens

| Token | Value |
|---|---|
| Background | `#FFFFFF` |
| Primary line and text | `#000000` |
| Secondary line | `#666666` |
| Optional band | `#F2F2F2` |
| Node border | 1.4 pt |
| Connector | 1.2–1.4 pt |
| Node font | 16–18 pt in PPT, 14–16 px in SVG |
| Title font | 24–28 pt in PPT |

Never introduce hue. Gray is allowed only for de-emphasis, guides, or secondary metadata.

## Node Grammar

Size every node from measured text, not from a fixed box. For decision diamonds, reserve a centered safe rectangle no larger than half the diamond width and height; expand the diamond until the wrapped text fits.

| Type | Shape | Use |
|---|---|---|
| `terminator` | Rounded rectangle / terminator | Start, end, entry, exit |
| `process` | Rectangle | Operation, transformation, computation |
| `decision` | Diamond | Binary or multi-way decision |
| `data` | Parallelogram | Input, output, dataset, artifact |
| `document` | Document shape | Report, paper, specification |
| `subprocess` | Predefined process | Nested or previously defined process |

Keep node labels verb-first where possible: “提取特征”, “筛选候选”, “生成掩膜”, not “特征提取模块”.

## Edge Grammar

- Default: solid black line with one arrowhead at the target.
- Decision branches: label every outgoing edge, typically “是 / 否” or “通过 / 不通过”.
- Dashed: optional path, feedback path, or asynchronous relation.
- Never use color to encode branch meaning.
- Avoid bidirectional arrows; split them into two explicit edges.
- Avoid edges that terminate on text or pass through unrelated nodes.

## Layout Rules

1. Choose one dominant direction: `TB` for method pipelines, `LR` for system/data pipelines.
2. Keep the main path visually dominant; place exception paths below or beside it.
3. Align nodes to a small set of columns or rows.
4. Use consistent gaps: approximately 0.45–0.6 node widths horizontally and 0.5–0.7 node heights vertically.
5. Minimize edge crossings. If a crossing is unavoidable, keep it orthogonal and unobstructed.
6. Group related nodes with a light gray band only when the grouping is semantically meaningful.
7. Do not use more than two levels of nesting in one figure.

## Typography

- Use a Chinese-capable font such as `Microsoft YaHei`, `Noto Sans CJK SC`, or `Source Han Sans SC`.
- Node labels: maximum two lines, preferably 4–14 Chinese characters.
- Edge labels: 2–6 characters, placed near the source vertex without touching the line or node.
- Titles: concise noun phrase, no decorative subtitle unless requested.
- Avoid all-caps English unless it is an established acronym.

## PPTX Rules

- Generate native auto shapes and line connectors with `scripts/flow-to-pptx.py`.
- Draw nodes before connectors so arrowheads are not hidden by node fills.
- Route converging TB edges explicitly: vertical departure, horizontal alignment, vertical entry.
- Route converging LR edges explicitly: horizontal departure, vertical alignment, horizontal entry.
- Route adjacent edges through dedicated gap lanes with distributed ports.
- Render each edge as one continuous open freeform polyline; never split one edge into disconnected connectors.
- The final segment must be perpendicular to the boundary of the target node.
- For TB side entries from above, prefer a single L-shaped route: vertical departure, then horizontal entry into the target's left or right boundary. Avoid an extra vertical segment after the horizontal turn; let converging edges share the final horizontal trunk.
- Use explicit layout hints for off-page returns and payment/document clusters: place return connectors on the right, align related document centers, keep same-row links horizontal, and keep the final document-to-end link vertical.
- Use `layout.decisionPorts` when a branch must leave from a specific diamond vertex and `layout.targetPorts` when it must enter a specific target boundary; the first node in an alignment group is the reference.
- Use `layout.spine` to keep the main axis centered with equal edge-to-edge gaps; anchor to the top and bottom blocks and grow the trunk rather than crowding the middle.
- Route overlap and crossing are allowed; routes may share trunks, branches, and arrowheads when layout benefits.
- Non-decision outgoing edges from the same source use one source port and one shared trunk, then fork at a common point.
- Decision outgoing edges normally use distinct vertices; match the source vertex to the target side and approach direction.
- For `layout.sharedBranches`, conditional edges from one decision share one source vertex and a common trunk. Split at each target lane and place the condition label at the fork corner, not near the source diamond.
- All incoming edges using the same target side merge at a common point, then share one final trunk and one target port.
- Center-align a decision's main forward child with the decision so the main trunk continues straight.
- For `layout.rightReturnBus` in TB layout, reserve the right side for one shared return node and its vertical bus. Binary decisions keep the main positive branch straight down from the bottom vertex to the next top boundary. Use a left recess only when the right vertex is already occupied by a return-bus edge and the same decision has a second forward branch; route that additional branch left, down, then into the clearest target side. Stack secondary forward branches on the left, and let converging outputs share the final target trunk. Reject branches leave from the right vertex and merge into the right bus; never duplicate the return node per branch.
- Ordinary multi-way adjacent forks enter the target top edge in TB layout or the left edge in LR layout.
- In LR layout, a decision's positive skip branch routes below for process/subprocess targets and above for data/document/terminator targets.
- Choose target sides from relative position: left side for sources on the right, right side for sources on the left, top side for sources below.
- Use obstacle-aware A* routing only to avoid nodes and reduce unnecessary crossings; never use diagonal segments.
- Place edge labels outside lines and nodes; branch labels must stay closer to the source vertex than to the target port.
- Do not insert SVG, PNG, or PDF as the only content.
- Keep every node, connector, label, and title editable.
- Use a 16:9 slide by default.
- Place the title above the flow area and keep a 0.5 inch safe margin.
- After generation, reopen the PPTX and verify shape count, connector count, and text content.
- If the user requests a theme match, preserve editability and change only fonts, spacing, and neutral grays.

## Anti-Patterns

Reject or revise diagrams with:

- Colorful gradients, shadows, glows, 3D blocks, clipart, or emoji.
- Hand-drawn wobble when the user asked for formal wireframes.
- More than one arrowhead style in the same diagram.
- Unlabeled decision branches.
- Dense paragraphs inside nodes.
- Diagonal spider-web layouts.
- connector lines hidden behind opaque node fills.
- A PPTX that is only a flattened screenshot.

## Mandatory Quality Gate

Do not save a PPTX unless the engine reports all blocking fields as empty: `title_overflow`, `text_overflow`, `node_overlaps`, `route_node_collisions`, `non_perpendicular_entries`, `label_collisions`, `diagonal_segments`, and `out_of_bounds`.

`route_overlaps` and `route_crossings` are allowed soft diagnostics. They must be reported, but they do not block output.

## Final Checklist

- [ ] One dominant direction.
- [ ] Consistent node shapes and spacing.
- [ ] All decision branches labeled.
- [ ] No color outside black, white, and gray.
- [ ] No clipped or overflowing text.
- [ ] No unexplained crossings.
- [ ] Editable source exists.
- [ ] PPTX shapes and connectors are native and editable.
