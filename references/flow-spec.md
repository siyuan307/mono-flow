# Flow Spec Schema

`flow.spec.json` is the renderer-independent source of truth.

## Root

| Field | Type | Required | Notes |
|---|---|---|---|
| `version` | number | yes | Must be `1`. |
| `title` | string | yes | Diagram title. |
| `direction` | string | yes | `TB` or `LR`. |
| `style` | object | yes | Must contain `palette: "mono"`. |
| `layout` | object | no | Optional renderer hints. Currently supports `rightReturnBus`. |
| `nodes` | array | yes | 1–100 nodes. |
| `edges` | array | yes | May be empty for a single-node diagram. |

## Style

| Field | Type | Default | Notes |
|---|---|---|---|
| `palette` | string | `mono` | Only `mono` is valid. |
| `fontFamily` | string | `Microsoft YaHei` | Must support Chinese when labels are Chinese. |
| `fontSize` | number | `18` | PPT point size. |
| `lineWidth` | number | `1.4` | Reserved for renderer-specific tuning. |

## Layout

| Field | Type | Required | Notes |
|---|---|---|---|
| `rightReturnBus` | object | no | Enables a shared right-side return node for TB diagrams. |
| `rightReturnBus.target` | string | yes when enabled | Existing node ID that receives all listed rejection edges. |
| `rightReturnBus.edgeIds` | string[] | yes when enabled | Non-empty, unique list of decision-originated edges that target the bus node. |
| `sharedBranches` | object[] | no | Conditional branch groups that share one decision exit and trunk. |
| `sharedBranches[].source` | string | yes | Existing decision node ID. |
| `sharedBranches[].edgeIds` | string[] | yes | At least two unique edges starting at `source`. |
| `sharedBranches[].side` | string | no | `left` or `right`; defaults to `left`. |
| `rightSideNodes` | string[] | no | Nodes placed to the right of the flow. |
| `leftOf` | [string, string][] | no | Pairs that place the first node left of the second. |
| `alignCenterX` | string[][] | no | Groups whose node centers share the same x coordinate. |
| `alignCenterY` | string[][] | no | Groups whose node centers share the same y coordinate. |
| `offsetX` | object | no | Numeric horizontal offsets keyed by node ID. |
| `offsetY` | object | no | Numeric vertical offsets keyed by node ID. |
| `decisionPorts` | object | no | Maps decision-edge IDs to `top`, `right`, `bottom`, or `left` source vertices. |
| `targetPorts` | object | no | Maps edge IDs to `top`, `right`, `bottom`, or `left` target boundaries. |
| `spine` | object | no | Centers listed nodes on one axis and spaces them evenly. |
| `spine.ids` | string[] | yes when enabled | Ordered top-to-bottom node IDs forming the main axis. |
| `spine.minGap` | number | no | Minimum edge-to-edge gap; the trunk grows downward when needed. Default `0.8`. |

```json
{
  "layout": {
    "rightReturnBus": {
      "target": "return_handling",
      "edgeIds": ["e_validate_fail", "e_supervisor_reject"]
    },
    "sharedBranches": [
      {
        "source": "amount_decision",
        "edgeIds": ["e_mid_amount", "e_high_amount"],
        "side": "left"
      }
    ]
  }
}
```

When enabled, the renderer places the target node on the right and merges rejection branches into a shared right-side bus. Binary decisions keep their main positive branch straight down. A left recess is used only when a decision has a return-bus edge on the right and at least two forward branches; the main forward branch stays straight, while additional forward branches stack on the left and route through the left recess. Converging outputs share the final target trunk. This rule is valid only for `direction: "TB"`.

`sharedBranches` makes the listed conditional edges leave the source decision from the same vertex, share a common trunk, and split at their target lanes. Each condition label is anchored at its fork corner rather than near the source diamond.

Use `rightSideNodes` for off-page return connectors, `leftOf` for side-by-side payment steps, `alignCenterX` for document/end alignment, `alignCenterY` for horizontal connectors, and `offsetX`/`offsetY` for fine horizontal or vertical adjustment. The first node in each alignment group is the reference. Use `decisionPorts` when a decision branch must leave from a specific vertex, and `targetPorts` when it must enter a specific target boundary. Same-row edges render as direct horizontal connectors; same-column edges remain vertical.

`spine` centers the listed nodes on one x-axis and distributes them vertically with equal edge-to-edge gaps, anchored at the topmost and bottommost nodes. If the gaps fall below `minGap`, the trunk extends downward to keep every block readable.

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
- Invalid `layout.rightReturnBus` target, edge list, direction, edge target, or non-decision source.
- Invalid `layout.sharedBranches` source, edge list, direction, side, or edge origin.
- Invalid `layout.rightSideNodes`, `layout.leftOf`, `layout.alignCenterX`, `layout.alignCenterY`, `layout.offsetX`, `layout.offsetY`, `layout.decisionPorts`, or `layout.targetPorts`.

Warnings require human judgment:

- Duplicate edges.
- Cycles.
- Nodes unreachable from a root.

## Layout Behavior

- Node dimensions are computed from measured text; diamonds receive a larger safe area.
- The slide grows to a custom size when a standard 16:9 slide would force text below 12 pt.
- Each edge renders as one continuous open freeform polyline with a single terminal arrowhead.
- The final segment must be perpendicular to the target boundary.
- In TB layout, a clear side entry from above uses a single L-shaped route: vertical departure, then horizontal entry. Converging edges share the final horizontal trunk when possible.
- Adjacent edges use dedicated gap lanes; skip, same-layer, and backward edges use obstacle-aware A* routing.
- Route overlap and crossing are allowed soft diagnostics.
- Non-decision outgoing edges from one source share a common port and trunk until a shared fork point.
- Decision outgoing edges normally use distinct vertices chosen to match the target side and approach direction; `layout.sharedBranches` is the explicit exception for shared conditional trunks.
- Shared branch labels are placed at their fork corners.
- Incoming edges to one target merge only when they use the same target side; different relative directions use separate target sides.
- Ordinary multi-way adjacent forks enter the target top edge in TB layout or the left edge in LR layout.
- In LR layout, a decision's positive skip branch routes below for process/subprocess targets and above for data/document/terminator targets.
- Branch labels are placed closer to the source vertex than to the target port.
- A decision's main forward child is center-aligned with the decision and normally receives the positive branch from the top.
- With `layout.rightReturnBus`, rejection edges share one right-side bus. Only additional forward branches on port-constrained decisions use left-vertex recess routing; binary positive branches remain straight.
- Generation fails instead of saving when title overflow, text overflow, node overlap, route-through-node, non-perpendicular arrow entry, label collision, diagonal segments, disconnected routes, or out-of-bounds geometry is detected.

## Authoring Rules

1. Model each meaningful action as one node.
2. Model each explicit transition as one edge.
3. Use `decision` only when the outgoing paths are semantically distinct.
4. Prefer `TB` for research methods and `LR` for system/data pipelines.
5. Use `layout.rightReturnBus` when multiple rejection paths share one right-side return node; do not duplicate the return node per branch.
6. Keep the canonical JSON even when the final deliverable is PPTX.
