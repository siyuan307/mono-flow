# Flow Spec Schema

`flow.spec.json` is the renderer-independent source of truth.

## Root

| Field | Type | Required | Notes |
|---|---|---|---|
| `version` | number | yes | Must be `1`. |
| `title` | string | yes | Diagram title. |
| `direction` | string | yes | `TB` or `LR`. |
| `style` | object | yes | Must contain `palette: "mono"`. |
| `nodes` | array | yes | 1–100 nodes. |
| `edges` | array | yes | May be empty for a single-node diagram. |

## Style

| Field | Type | Default | Notes |
|---|---|---|---|
| `palette` | string | `mono` | Only `mono` is valid. |
| `fontFamily` | string | `Microsoft YaHei` | Must support Chinese when labels are Chinese. |
| `fontSize` | number | `18` | PPT point size. |
| `lineWidth` | number | `1.4` | Reserved for renderer-specific tuning. |

## Node

| Field | Type | Required | Notes |
|---|---|---|---|
| `id` | string | yes | Unique within the diagram. |
| `type` | string | yes | `process`, `decision`, `terminator`, `data`, `document`, `subprocess`. |
| `label` | string | yes | Maximum 80 characters; target two lines or fewer. |
| `lane` | string | no | Reserved for swimlane expansion. |

## Edge

| Field | Type | Required | Notes |
|---|---|---|---|
| `id` | string | yes | Unique within the diagram. |
| `from` | string | yes | Existing node ID. |
| `to` | string | yes | Existing node ID. |
| `label` | string | no | Maximum 30 characters. |
| `style` | string | no | `solid` or `dashed`. |

## Validation Behavior

`scripts/flow-tool.mjs validate` returns JSON with `ok`, `errors`, `warnings`, and `stats`.

Errors block rendering:

- Unsupported version.
- Missing title.
- Invalid direction.
- Non-monochrome palette.
- Missing or duplicate node IDs.
- Invalid node type.
- Missing or overlong node label.
- Missing or duplicate edge IDs.
- Dangling edges.
- Self-loop edges.
- Overlong edge labels.

Warnings require human judgment:

- Duplicate edges.
- Cycles.
- Nodes unreachable from a root.

## Layout Behavior

- Node dimensions are computed from measured text; diamonds receive a larger safe area.
- The slide grows to a custom size when a standard 16:9 slide would force text below 12 pt.
- Each edge renders as one continuous open freeform polyline with a single terminal arrowhead.
- The final segment must be perpendicular to the target boundary.
- Adjacent edges use dedicated gap lanes; skip, same-layer, and backward edges use obstacle-aware A* routing.
- Route overlap and crossing are allowed soft diagnostics.
- Non-decision outgoing edges from one source share a common port and trunk until a shared fork point.
- Decision outgoing edges use distinct vertices chosen to match the target side and approach direction.
- Incoming edges to one target merge only when they use the same target side; different relative directions use separate target sides.
- Ordinary multi-way adjacent forks enter the target top edge in TB layout or the left edge in LR layout.
- In LR layout, a decision's positive skip branch routes below for process/subprocess targets and above for data/document/terminator targets.
- Branch labels are placed closer to the source vertex than to the target port.
- A decision's main forward child is center-aligned with the decision.
- Generation fails instead of saving when title overflow, text overflow, node overlap, route-through-node, non-perpendicular arrow entry, label collision, diagonal segments, disconnected routes, or out-of-bounds geometry is detected.

## Authoring Rules

1. Model each meaningful action as one node.
2. Model each explicit transition as one edge.
3. Use `decision` only when the outgoing paths are semantically distinct.
4. Prefer `TB` for research methods and `LR` for system/data pipelines.
5. Keep the canonical JSON even when the final deliverable is PPTX.
