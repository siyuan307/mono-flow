#!/usr/bin/env python3
import json
import sys
from collections import defaultdict, deque
from pathlib import Path

from PIL import ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


BLACK = RGBColor(0, 0, 0)
WHITE = RGBColor(255, 255, 255)
EPS = 0.0001
STANDARD_SLIDE = (13.333, 7.5)
TITLE_AREA = 1.25
SIDE_MARGIN = 0.55
BOTTOM_MARGIN = 0.45
MIN_FONT_SIZE = 12
TEXT_PAD_X = 0.16
TEXT_PAD_Y = 0.12
SHAPES = {
    "process": MSO_SHAPE.FLOWCHART_PROCESS,
    "decision": MSO_SHAPE.FLOWCHART_DECISION,
    "terminator": MSO_SHAPE.FLOWCHART_TERMINATOR,
    "data": MSO_SHAPE.PARALLELOGRAM,
    "document": MSO_SHAPE.FLOWCHART_DOCUMENT,
    "subprocess": MSO_SHAPE.FLOWCHART_PREDEFINED_PROCESS,
}
NODE_SIZES = {
    "process": (2.25, 0.82),
    "decision": (2.05, 1.18),
    "terminator": (1.75, 0.68),
    "data": (2.25, 0.82),
    "document": (2.25, 0.92),
    "subprocess": (2.25, 0.82),
}
FONT_CANDIDATES = {
    "Microsoft YaHei": [r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\msyh.ttf"],
    "Noto Sans CJK SC": [r"C:\Windows\Fonts\NotoSansCJK-Regular.ttc"],
    "Source Han Sans SC": [r"C:\Windows\Fonts\SourceHanSansSC-Regular.otf"],
}


def load_spec(path):
    spec = json.loads(Path(path).read_text(encoding="utf-8"))
    if spec.get("version") != 1:
        raise ValueError("version must be 1")
    if spec.get("direction") not in {"TB", "LR"}:
        raise ValueError("direction must be TB or LR")
    if spec.get("style", {}).get("palette") != "mono":
        raise ValueError("style.palette must be mono")
    nodes = spec.get("nodes")
    edges = spec.get("edges")
    if not isinstance(nodes, list) or not nodes:
        raise ValueError("at least one node is required")
    if not isinstance(edges, list):
        raise ValueError("edges must be an array")
    ids = set()
    for node in nodes:
        if not node.get("id") or not node.get("label"):
            raise ValueError("each node needs id and label")
        if node["id"] in ids:
            raise ValueError(f"duplicate node id: {node['id']}")
        if node.get("type") not in SHAPES:
            raise ValueError(f"unsupported node type: {node.get('type')}")
        ids.add(node["id"])
    edge_ids = set()
    edge_map = {}
    node_map = {node["id"]: node for node in nodes}
    for edge in edges:
        if not edge.get("id"):
            raise ValueError("each edge needs a non-empty id")
        if edge["id"] in edge_ids:
            raise ValueError(f"duplicate edge id: {edge['id']}")
        edge_ids.add(edge["id"])
        if edge.get("from") not in ids or edge.get("to") not in ids:
            raise ValueError(f"dangling edge: {edge.get('from')} -> {edge.get('to')}")
        edge_map[edge["id"]] = edge
    layout = spec.get("layout", {})
    if not isinstance(layout, dict):
        raise ValueError("layout must be an object")
    bus = layout.get("rightReturnBus")
    if bus is not None:
        if spec["direction"] != "TB":
            raise ValueError("layout.rightReturnBus requires TB direction")
        if not isinstance(bus, dict):
            raise ValueError("layout.rightReturnBus must be an object")
        target = bus.get("target")
        if target not in ids:
            raise ValueError("layout.rightReturnBus.target must reference an existing node")
        bus_edge_ids = bus.get("edgeIds")
        if not isinstance(bus_edge_ids, list) or not bus_edge_ids:
            raise ValueError("layout.rightReturnBus.edgeIds must be a non-empty array")
        if len(set(bus_edge_ids)) != len(bus_edge_ids):
            raise ValueError("layout.rightReturnBus.edgeIds must be unique")
        for edge_id in bus_edge_ids:
            if edge_id not in edge_map:
                raise ValueError(f"layout.rightReturnBus references unknown edge: {edge_id}")
            edge = edge_map[edge_id]
            if edge["to"] != target:
                raise ValueError(f"layout.rightReturnBus edge must target the bus node: {edge_id}")
            if node_map[edge["from"]].get("type") != "decision":
                raise ValueError(f"layout.rightReturnBus edge source must be a decision: {edge_id}")
    shared_branches = layout.get("sharedBranches", [])
    if not isinstance(shared_branches, list):
        raise ValueError("layout.sharedBranches must be an array")
    for group in shared_branches:
        if not isinstance(group, dict):
            raise ValueError("each layout.sharedBranches item must be an object")
        source = group.get("source")
        if source not in ids or node_map[source].get("type") != "decision":
            raise ValueError("layout.sharedBranches.source must reference a decision node")
        if spec["direction"] != "TB":
            raise ValueError("layout.sharedBranches requires TB direction")
        if group.get("side", "left") not in {"left", "right"}:
            raise ValueError("layout.sharedBranches.side must be left or right")
        group_edge_ids = group.get("edgeIds")
        if not isinstance(group_edge_ids, list) or len(group_edge_ids) < 2:
            raise ValueError("layout.sharedBranches.edgeIds must contain at least two edges")
        if len(set(group_edge_ids)) != len(group_edge_ids):
            raise ValueError("layout.sharedBranches.edgeIds must be unique")
        for edge_id in group_edge_ids:
            if edge_id not in edge_map:
                raise ValueError(f"layout.sharedBranches references unknown edge: {edge_id}")
            if edge_map[edge_id]["from"] != source:
                raise ValueError(f"layout.sharedBranches edge must start at the source: {edge_id}")
    right_side_nodes = layout.get("rightSideNodes", [])
    if not isinstance(right_side_nodes, list) or any(node_id not in ids for node_id in right_side_nodes):
        raise ValueError("layout.rightSideNodes must reference existing nodes")
    if len(set(right_side_nodes)) != len(right_side_nodes):
        raise ValueError("layout.rightSideNodes must be unique")
    for key in ["alignCenterX", "alignCenterY"]:
        groups = layout.get(key, [])
        if not isinstance(groups, list):
            raise ValueError(f"layout.{key} must be an array")
        for group in groups:
            if not isinstance(group, list) or len(group) < 2 or any(node_id not in ids for node_id in group):
                raise ValueError(f"layout.{key} groups must contain at least two existing nodes")
            if len(set(group)) != len(group):
                raise ValueError(f"layout.{key} groups must be unique")
    left_of = layout.get("leftOf", [])
    if not isinstance(left_of, list):
        raise ValueError("layout.leftOf must be an array")
    for pair in left_of:
        if not isinstance(pair, list) or len(pair) != 2 or any(node_id not in ids for node_id in pair):
            raise ValueError("layout.leftOf entries must reference two existing nodes")
    offset_x = layout.get("offsetX", {})
    if not isinstance(offset_x, dict) or any(node_id not in ids or not isinstance(value, (int, float)) for node_id, value in offset_x.items()):
        raise ValueError("layout.offsetX must map existing nodes to numeric offsets")
    offset_y = layout.get("offsetY", {})
    if not isinstance(offset_y, dict) or any(node_id not in ids or not isinstance(value, (int, float)) for node_id, value in offset_y.items()):
        raise ValueError("layout.offsetY must map existing nodes to numeric offsets")
    decision_ports = layout.get("decisionPorts", {})
    if not isinstance(decision_ports, dict):
        raise ValueError("layout.decisionPorts must be an object")
    for edge_id, side in decision_ports.items():
        if edge_id not in edge_map or node_map[edge_map[edge_id]["from"]].get("type") != "decision":
            raise ValueError("layout.decisionPorts must reference decision-originated edges")
        if side not in {"top", "right", "bottom", "left"}:
            raise ValueError("layout.decisionPorts sides must be top, right, bottom, or left")
    target_ports = layout.get("targetPorts", {})
    if not isinstance(target_ports, dict):
        raise ValueError("layout.targetPorts must be an object")
    for edge_id, side in target_ports.items():
        if edge_id not in edge_map:
            raise ValueError("layout.targetPorts must reference existing edges")
        if side not in {"top", "right", "bottom", "left"}:
            raise ValueError("layout.targetPorts sides must be top, right, bottom, or left")
    spine = layout.get("spine", {})
    if spine:
        if not isinstance(spine, dict):
            raise ValueError("layout.spine must be an object")
        spine_ids = spine.get("ids", [])
        if not isinstance(spine_ids, list) or len(spine_ids) < 2:
            raise ValueError("layout.spine.ids must contain at least two node IDs")
        if len(set(spine_ids)) != len(spine_ids) or any(node_id not in ids for node_id in spine_ids):
            raise ValueError("layout.spine.ids must be unique existing node IDs")
    return spec


def build_layers(spec):
    nodes = spec["nodes"]
    edges = spec["edges"]
    indegree = {node["id"]: 0 for node in nodes}
    outgoing = defaultdict(list)
    for edge in edges:
        indegree[edge["to"]] += 1
        outgoing[edge["from"]].append(edge["to"])
    queue = deque(node["id"] for node in nodes if indegree[node["id"]] == 0)
    layers = []
    placed = set()
    while queue:
        layer = list(queue)
        queue.clear()
        layers.append(layer)
        for node_id in layer:
            placed.add(node_id)
            for target in outgoing[node_id]:
                indegree[target] -= 1
                if indegree[target] == 0:
                    queue.append(target)
    remaining = [node["id"] for node in nodes if node["id"] not in placed]
    for node_id in remaining:
        layers.append([node_id])
    return layers


def load_font(font_family, size_pt):
    pixel_size = max(8, int(round(size_pt * 96 / 72)))
    candidates = FONT_CANDIDATES.get(font_family, [])
    candidates += [r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\simhei.ttf"]
    for path in candidates:
        if Path(path).exists():
            return ImageFont.truetype(path, pixel_size)
    return ImageFont.load_default()


def text_width(text, font):
    return font.getlength(text) / 96


def line_height(font):
    box = font.getbbox("国Ag")
    return max(0.12, (box[3] - box[1]) / 96 * 1.22)


def tokenize(text):
    tokens = []
    buffer = ""
    for char in text:
        if char.isascii() and (char.isalnum() or char in "/-_."):
            buffer += char
        else:
            if buffer:
                tokens.append(buffer)
                buffer = ""
            tokens.append(char)
    if buffer:
        tokens.append(buffer)
    return tokens


def wrap_text(text, font, max_width):
    lines = []
    for paragraph in str(text).split("\n"):
        if not paragraph:
            lines.append("")
            continue
        current = ""
        for token in tokenize(paragraph):
            trial = current + token
            if current and text_width(trial, font) > max_width:
                lines.append(current.rstrip())
                current = token.lstrip()
            else:
                current = trial
        lines.append(current.rstrip())
    return lines or [""]


def measure_node(node, font_size, font_family):
    base_width, base_height = NODE_SIZES[node["type"]]
    font = load_font(font_family, font_size)
    height_per_line = line_height(font)
    best = None
    for extra_width in [0, 0.25, 0.5, 0.75, 1.0, 1.5, 2.0]:
        candidate_width = base_width + extra_width
        if node["type"] == "decision":
            max_text_width = candidate_width / 2 - TEXT_PAD_X
        else:
            max_text_width = candidate_width - 2 * TEXT_PAD_X
        lines = wrap_text(node["label"], font, max_text_width)
        measured_width = max(text_width(line, font) for line in lines)
        measured_height = len(lines) * height_per_line
        if node["type"] == "decision":
            width = max(base_width, 2 * (measured_width + TEXT_PAD_X))
            height = max(base_height, 2 * (measured_height + TEXT_PAD_Y))
        else:
            width = max(base_width, measured_width + 2 * TEXT_PAD_X)
            height = max(base_height, measured_height + 2 * TEXT_PAD_Y)
        score = width * height + max(0, len(lines) - 3) * 0.4
        if best is None or score < best[0]:
            best = (score, width, height, lines, measured_width, measured_height)
    _, width, height, lines, measured_width, measured_height = best
    return {
        "width": width,
        "height": height,
        "lines": lines,
        "text_width": measured_width,
        "text_height": measured_height,
        "line_height": height_per_line,
    }


def align_main_children(spec, positions, layer_index, direction):
    requests = defaultdict(list)
    positive_labels = {"是", "yes", "y", "true", "通过"}
    bus_edge_ids = set(spec.get("layout", {}).get("rightReturnBus", {}).get("edgeIds", []))
    for node in spec["nodes"]:
        if node.get("type") != "decision":
            continue
        outgoing_edges = [edge for edge in spec["edges"] if edge["from"] == node["id"]]
        if len(outgoing_edges) < 2:
            continue
        main_edge = next((edge for edge in outgoing_edges if str(edge.get("label", "")).strip().lower() in positive_labels), None)
        if main_edge is None:
            main_edge = next((edge for edge in outgoing_edges if edge["id"] not in bus_edge_ids and layer_index[edge["to"]] > layer_index[node["id"]]), None)
        if main_edge is None:
            continue
        target_id = main_edge["to"]
        if layer_index[target_id] != layer_index[node["id"]] + 1:
            continue
        requests[layer_index[target_id]].append((node["id"], target_id))
    for depth, pairs in requests.items():
        deltas = []
        for source_id, target_id in pairs:
            sx, sy, sw, sh = positions[source_id]
            tx, ty, tw, th = positions[target_id]
            if direction == "TB":
                deltas.append((sx + sw / 2) - (tx + tw / 2))
            else:
                deltas.append((sy + sh / 2) - (ty + th / 2))
        delta = sum(deltas) / len(deltas)
        for node_id, node_depth in layer_index.items():
            if node_depth != depth:
                continue
            x, y, width, height = positions[node_id]
            if direction == "TB":
                positions[node_id] = (x + delta, y, width, height)
            else:
                positions[node_id] = (x, y + delta, width, height)
        if direction == "TB" and len(pairs) == 1 and spec.get("layout", {}).get("rightReturnBus"):
            main_id = pairs[0][1]
            layer_ids = [node_id for node_id, node_depth in layer_index.items() if node_depth == depth]
            other_ids = sorted((node_id for node_id in layer_ids if node_id != main_id), key=lambda node_id: positions[node_id][0])
            if other_ids:
                main_x, main_y, main_width, main_height = positions[main_id]
                gap = 0.55
                cursor = main_x - gap
                for node_id in reversed(other_ids):
                    _x, y, width, height = positions[node_id]
                    positions[node_id] = (cursor - width, y, width, height)
                    cursor -= width + gap


def apply_right_return_bus_layout(spec, positions):
    bus = spec.get("layout", {}).get("rightReturnBus")
    if not bus:
        return
    target_id = bus["target"]
    max_right = max(x + width for node_id, (x, _y, width, _height) in positions.items() if node_id != target_id)
    min_top = min(y for _x, y, _width, _height in positions.values())
    max_bottom = max(y + height for _x, y, _width, height in positions.values())
    _x, _y, width, height = positions[target_id]
    positions[target_id] = (max_right + 1.3, (min_top + max_bottom - height) / 2, width, height)


def apply_layout_hints(spec, positions):
    layout = spec.get("layout", {})
    for group in layout.get("alignCenterX", []):
        reference_id = group[0]
        center = positions[reference_id][0] + positions[reference_id][2] / 2
        for node_id in group:
            _x, y, width, height = positions[node_id]
            positions[node_id] = (center - width / 2, y, width, height)
    for group in layout.get("alignCenterY", []):
        reference_id = group[0]
        center = positions[reference_id][1] + positions[reference_id][3] / 2
        for node_id in group:
            x, _y, width, height = positions[node_id]
            positions[node_id] = (x, center - height / 2, width, height)
    for node_id, offset in layout.get("offsetX", {}).items():
        x, y, width, height = positions[node_id]
        positions[node_id] = (x + offset, y, width, height)
    for node_id, offset in layout.get("offsetY", {}).items():
        x, y, width, height = positions[node_id]
        positions[node_id] = (x, y + offset, width, height)
    for node_id, reference_id in layout.get("leftOf", []):
        reference_x, _reference_y, _reference_width, _reference_height = positions[reference_id]
        _x, y, width, height = positions[node_id]
        positions[node_id] = (reference_x - width - 0.55, y, width, height)
    for node_id in layout.get("rightSideNodes", []):
        max_right = max(x + width for x, _y, width, _height in positions.values())
        _x, y, width, height = positions[node_id]
        positions[node_id] = (max_right + 0.65, y, width, height)


def apply_spine_layout(spec, positions):
    spine = spec.get("layout", {}).get("spine")
    if not spine:
        return
    ids = spine.get("ids", [])
    if len(ids) < 2:
        return
    spine_x = sum(positions[node_id][0] + positions[node_id][2] / 2 for node_id in ids) / len(ids)
    top = min(positions[node_id][1] for node_id in ids)
    bottom = max(positions[node_id][1] + positions[node_id][3] for node_id in ids)
    sum_height = sum(positions[node_id][3] for node_id in ids)
    gap = (bottom - top - sum_height) / (len(ids) - 1)
    min_gap = spine.get("minGap", 0.8)
    if gap < min_gap:
        gap = min_gap
    y = top
    for node_id in ids:
        _x, _y, width, height = positions[node_id]
        positions[node_id] = (spine_x - width / 2, y, width, height)
        y += height + gap


def layout_natural(spec, font_size):
    direction = spec["direction"]
    font_family = spec.get("style", {}).get("fontFamily", "Microsoft YaHei")
    node_metrics = {node["id"]: measure_node(node, font_size, font_family) for node in spec["nodes"]}
    layers = build_layers(spec)
    layer_index = {}
    positions = {}
    layer_bounds = {}
    edge_counts = defaultdict(int)
    temporary_layers = {node_id: depth for depth, layer in enumerate(layers) for node_id in layer}
    for edge in spec["edges"]:
        depth_delta = temporary_layers[edge["to"]] - temporary_layers[edge["from"]]
        if depth_delta == 1:
            edge_counts[temporary_layers[edge["from"]]] += 1

    if direction == "TB":
        y = 0.0
        for depth, layer in enumerate(layers):
            layer_height = max(node_metrics[node_id]["height"] for node_id in layer)
            gap = 0.55 + 0.22 * edge_counts.get(depth, 0)
            widths = [node_metrics[node_id]["width"] for node_id in layer]
            gap_x = 0.55
            total_width = sum(widths) + gap_x * (len(layer) - 1)
            x = -total_width / 2
            layer_top = y
            for node_id, width in zip(layer, widths):
                metrics = node_metrics[node_id]
                positions[node_id] = (x, y, width, metrics["height"])
                layer_index[node_id] = depth
                x += width + gap_x
            layer_bounds[depth] = (layer_top, layer_top + layer_height)
            y += layer_height + gap
    else:
        x = 0.0
        for depth, layer in enumerate(layers):
            layer_width = max(node_metrics[node_id]["width"] for node_id in layer)
            gap = 0.55 + 0.22 * edge_counts.get(depth, 0)
            heights = [node_metrics[node_id]["height"] for node_id in layer]
            gap_y = 0.55
            total_height = sum(heights) + gap_y * (len(layer) - 1)
            y = -total_height / 2
            layer_left = x
            for node_id, height in zip(layer, heights):
                metrics = node_metrics[node_id]
                positions[node_id] = (x, y, metrics["width"], height)
                layer_index[node_id] = depth
                y += height + gap_y
            layer_bounds[depth] = (layer_left, layer_left + layer_width)
            x += layer_width + gap
    align_main_children(spec, positions, layer_index, direction)
    apply_spine_layout(spec, positions)
    apply_right_return_bus_layout(spec, positions)
    apply_layout_hints(spec, positions)
    return node_metrics, positions, layer_index, layer_bounds


def edge_kind(edge, layer_index):
    depth_delta = layer_index[edge["to"]] - layer_index[edge["from"]]
    if depth_delta == 1:
        return "adjacent"
    if depth_delta == 0:
        return "same"
    return "skip"


def segment_key(start, end):
    first = (round(start[0], 4), round(start[1], 4))
    second = (round(end[0], 4), round(end[1], 4))
    return tuple(sorted((first, second)))


def segments_cross(first_start, first_end, second_start, second_end):
    first_horizontal = abs(first_start[1] - first_end[1]) < EPS
    second_horizontal = abs(second_start[1] - second_end[1]) < EPS
    if first_horizontal == second_horizontal:
        return False
    if first_horizontal:
        horizontal_start, horizontal_end = first_start, first_end
        vertical_start, vertical_end = second_start, second_end
    else:
        horizontal_start, horizontal_end = second_start, second_end
        vertical_start, vertical_end = first_start, first_end
    x = vertical_start[0]
    y = horizontal_start[1]
    return (
        min(horizontal_start[0], horizontal_end[0]) - EPS <= x <= max(horizontal_start[0], horizontal_end[0]) + EPS
        and min(vertical_start[1], vertical_end[1]) - EPS <= y <= max(vertical_start[1], vertical_end[1]) + EPS
    )


def merge_points(*groups):
    merged = []
    for group in groups:
        for point in group:
            if merged and abs(point[0] - merged[-1][0]) + abs(point[1] - merged[-1][1]) < EPS:
                continue
            merged.append(point)
    return merged


def simplify_points(points):
    simplified = []
    for point in points:
        if simplified and abs(point[0] - simplified[-1][0]) + abs(point[1] - simplified[-1][1]) < EPS:
            continue
        simplified.append(point)
        while len(simplified) >= 3:
            first, middle, last = simplified[-3:]
            horizontal = abs(first[1] - middle[1]) < EPS and abs(middle[1] - last[1]) < EPS
            vertical = abs(first[0] - middle[0]) < EPS and abs(middle[0] - last[0]) < EPS
            if horizontal or vertical:
                simplified.pop(-2)
            else:
                break
    return simplified


def astar_orthogonal_route(start, end, positions, used_segments, used_geometry=None):
    import heapq

    clearance = 0.14
    used_geometry = used_geometry or []
    obstacles = []
    xs = {start[0], end[0]}
    ys = {start[1], end[1]}
    for x, y, width, height in positions.values():
        obstacles.append((x - clearance, y - clearance, width + 2 * clearance, height + 2 * clearance))
        xs.update([x - clearance, x, x + width / 2, x + width, x + width + clearance])
        ys.update([y - clearance, y, y + height / 2, y + height, y + height + clearance])
    min_x = min(xs)
    max_x = max(xs)
    min_y = min(ys)
    max_y = max(ys)
    for index in range(6):
        xs.update([min_x - 0.22 * (index + 1), max_x + 0.22 * (index + 1)])
        ys.update([min_y - 0.22 * (index + 1), max_y + 0.22 * (index + 1)])
    xs = sorted(round(value, 4) for value in xs)
    ys = sorted(round(value, 4) for value in ys)
    xs = sorted(set(xs + [round((first + second) / 2, 4) for first, second in zip(xs, xs[1:])]))
    ys = sorted(set(ys + [round((first + second) / 2, 4) for first, second in zip(ys, ys[1:])]))
    x_index = {value: index for index, value in enumerate(xs)}
    y_index = {value: index for index, value in enumerate(ys)}
    start_index = (x_index[round(start[0], 4)], y_index[round(start[1], 4)])
    end_index = (x_index[round(end[0], 4)], y_index[round(end[1], 4)])
    directions = [(1, 0), (-1, 0), (0, 1), (0, -1)]
    queue = [(0.0, start_index[0], start_index[1], -1)]
    costs = {(start_index[0], start_index[1], -1): 0.0}
    parents = {}
    found = False
    terminal_state = None
    while queue:
        cost, ix, iy, previous_direction = heapq.heappop(queue)
        state = (ix, iy, previous_direction)
        if cost > costs.get(state, float("inf")) + EPS:
            continue
        if (ix, iy) == end_index:
            found = True
            terminal_state = state
            break
        for direction_index, (dx, dy) in enumerate(directions):
            nx, ny = ix + dx, iy + dy
            if nx < 0 or ny < 0 or nx >= len(xs) or ny >= len(ys):
                continue
            first = (xs[ix], ys[iy])
            second = (xs[nx], ys[ny])
            if any(segment_intersects_rect(first, second, obstacle, 0.0) for obstacle in obstacles):
                continue
            key = segment_key(first, second)
            if key in used_segments:
                continue
            bend = 0.35 if previous_direction >= 0 and previous_direction != direction_index else 0.0
            overlap_penalty = sum(0.05 for used_start, used_end in used_geometry if segments_overlap(first, second, used_start, used_end))
            crossing_penalty = sum(0.05 for used_start, used_end in used_geometry if segments_cross(first, second, used_start, used_end))
            next_cost = cost + abs(second[0] - first[0]) + abs(second[1] - first[1]) + bend + overlap_penalty + crossing_penalty
            next_state = (nx, ny, direction_index)
            if next_cost + EPS >= costs.get(next_state, float("inf")):
                continue
            costs[next_state] = next_cost
            parents[next_state] = state
            heapq.heappush(queue, (next_cost, nx, ny, direction_index))
    if not found:
        return None
    state = terminal_state
    points = [(xs[end_index[0]], ys[end_index[1]])]
    while state in parents:
        state = parents[state]
        points.append((xs[state[0]], ys[state[1]]))
    points.reverse()
    return simplify_points(points)


def node_port(rect, side, fraction):
    x, y, width, height = rect
    if side == "right":
        port = (x + width, y + height * fraction)
        return port, (port[0] + 0.16, port[1])
    if side == "left":
        port = (x, y + height * fraction)
        return port, (port[0] - 0.16, port[1])
    if side == "top":
        port = (x + width * fraction, y)
        return port, (port[0], port[1] - 0.16)
    port = (x + width * fraction, y + height)
    return port, (port[0], port[1] + 0.16)


def choose_target_side(edge, positions, layer_index, incoming, direction, node_types):
    source = positions[edge["from"]]
    target = positions[edge["to"]]
    source_center = (source[0] + source[2] / 2, source[1] + source[3] / 2)
    target_center = (target[0] + target[2] / 2, target[1] + target[3] / 2)
    target_edges = incoming[edge["to"]]
    previous_depth = layer_index[edge["to"]] - 1
    same_previous_edges = [candidate for candidate in target_edges if layer_index[candidate["from"]] == previous_depth]
    if len(target_edges) == 2 and len(same_previous_edges) == 2:
        first = positions[same_previous_edges[0]["from"]]
        second = positions[same_previous_edges[1]["from"]]
        if direction == "TB":
            first_center = first[0] + first[2] / 2
            second_center = second[0] + second[2] / 2
            if min(first_center, second_center) < target_center[0] < max(first_center, second_center):
                return "top"
        else:
            first_center = first[1] + first[3] / 2
            second_center = second[1] + second[3] / 2
            if min(first_center, second_center) < target_center[1] < max(first_center, second_center):
                return "left"
    if node_types.get(edge["from"]) == "decision" and layer_index[edge["to"]] > layer_index[edge["from"]] + 1:
        label = str(edge.get("label", "")).strip().lower()
        positive = {"是", "yes", "y", "true", "通过"}
        negative = {"否", "no", "n", "false", "不通过"}
        if label in positive:
            return "left" if direction == "TB" else "top"
        if label in negative:
            return "right" if direction == "TB" else "bottom"
    if direction == "TB":
        delta_x = target_center[0] - source_center[0]
        delta_y = target_center[1] - source_center[1]
        if abs(delta_x) > 0.35:
            return "left" if delta_x > 0 else "right"
        return "top" if delta_y > 0 else "bottom"
    delta_x = target_center[0] - source_center[0]
    delta_y = target_center[1] - source_center[1]
    if abs(delta_y) > 0.35:
        return "top" if delta_y > 0 else "bottom"
    return "left" if delta_x > 0 else "right"


def decision_source_port(rect, side):
    x, y, width, height = rect
    if side == "left":
        return (x, y + height / 2)
    if side == "right":
        return (x + width, y + height / 2)
    if side == "top":
        return (x + width / 2, y)
    return (x + width / 2, y + height)


def simple_horizontal_route(source_rect, target_rect, target_side, positions, source_id, target_id):
    if target_side not in {"left", "right"}:
        return None
    source_center_y = source_rect[1] + source_rect[3] / 2
    target_center_y = target_rect[1] + target_rect[3] / 2
    if abs(source_center_y - target_center_y) > 0.05:
        return None
    source_center_x = source_rect[0] + source_rect[2] / 2
    target_center_x = target_rect[0] + target_rect[2] / 2
    if target_side == "left" and source_center_x < target_center_x:
        start = (source_rect[0] + source_rect[2], source_center_y)
        end = (target_rect[0], target_center_y)
    elif target_side == "right" and source_center_x > target_center_x:
        start = (source_rect[0], source_center_y)
        end = (target_rect[0] + target_rect[2], target_center_y)
    else:
        return None
    for node_id, rect in positions.items():
        if node_id in {source_id, target_id}:
            continue
        if segment_intersects_rect(start, end, rect):
            return None
    return [start, end]


def simple_side_entry_route(start, target_port, positions, source_id, target_id, side):
    if side not in {"left", "right"} or start[1] >= target_port[1] - EPS:
        return None
    bend = (start[0], target_port[1])
    points = [start, bend, target_port]
    for first, second in zip(points, points[1:]):
        for node_id, rect in positions.items():
            if node_id in {source_id, target_id}:
                continue
            if segment_intersects_rect(first, second, rect):
                return None
    return simplify_points(points)


def choose_clear_channel(start, target_merge, in_side, positions, channel_index, ignore_ids=()):
    obstacle_rects = [rect for node_id, rect in positions.items() if node_id not in ignore_ids]
    for offset in range(12):
        distance = 0.35 + 0.22 * (channel_index + offset)
        if in_side == "right":
            channel_x = max(x + width for x, _y, width, _height in positions.values()) + distance
            candidate = [(channel_x, start[1]), (channel_x, target_merge[1]), target_merge]
        elif in_side == "left":
            channel_x = min(x for x, _y, _width, _height in positions.values()) - distance
            candidate = [(channel_x, start[1]), (channel_x, target_merge[1]), target_merge]
        elif in_side == "bottom":
            channel_y = max(y + height for _x, y, _width, height in positions.values()) + distance
            candidate = [(start[0], channel_y), (target_merge[0], channel_y), target_merge]
        else:
            channel_y = min(y for _x, y, _width, _height in positions.values()) - distance
            candidate = [(start[0], channel_y), (target_merge[0], channel_y), target_merge]
        points = [start] + candidate
        if not any(segment_intersects_rect(first, second, rect) for first, second in zip(points, points[1:]) for rect in obstacle_rects):
            return candidate
    return candidate


def assign_routes(spec, positions, layer_index, layer_bounds):
    direction = spec["direction"]
    edge_order = {edge["id"]: index for index, edge in enumerate(spec["edges"])}
    routing_edges = sorted(spec["edges"], key=lambda edge: edge["from"])
    layer_nodes = defaultdict(list)
    for node_id, depth in layer_index.items():
        layer_nodes[depth].append(node_id)
    for depth, node_ids in layer_nodes.items():
        node_ids.sort(key=lambda node_id: (positions[node_id][0], positions[node_id][1]) if direction == "TB" else (positions[node_id][1], positions[node_id][0]))
    if direction == "TB":
        layer_bounds = {
            depth: (
                min(positions[node_id][1] for node_id in node_ids),
                max(positions[node_id][1] + positions[node_id][3] for node_id in node_ids),
            )
            for depth, node_ids in layer_nodes.items()
        }
    else:
        layer_bounds = {
            depth: (
                min(positions[node_id][0] for node_id in node_ids),
                max(positions[node_id][0] + positions[node_id][2] for node_id in node_ids),
            )
            for depth, node_ids in layer_nodes.items()
        }

    kinds = {}
    target_sides = {}
    incoming = defaultdict(list)
    outgoing = defaultdict(list)
    for edge in routing_edges:
        kinds[edge["id"]] = edge_kind(edge, layer_index)
        incoming[edge["to"]].append(edge)
        outgoing[edge["from"]].append(edge)
    node_types = {node["id"]: node.get("type") for node in spec["nodes"]}
    edge_by_id = {edge["id"]: edge for edge in routing_edges}
    for edge in routing_edges:
        target_sides[edge["id"]] = choose_target_side(edge, positions, layer_index, incoming, direction, node_types)

    bus = spec.get("layout", {}).get("rightReturnBus")
    bus_edge_ids = set(bus["edgeIds"]) if bus else set()
    recess_edge_ids = set()
    if bus:
        for edge_id in bus_edge_ids:
            target_sides[edge_id] = "left"
        for source_id in {edge_by_id[edge_id]["from"] for edge_id in bus_edge_ids}:
            forward_edges = [
                edge for edge in outgoing[source_id]
                if edge["id"] not in bus_edge_ids and layer_index[edge["to"]] > layer_index[source_id]
            ]
            if len(forward_edges) < 2:
                continue
            positive_labels = {"是", "yes", "y", "true", "通过"}
            main_edge = next(
                (edge for edge in forward_edges if str(edge.get("label", "")).strip().lower() in positive_labels),
                forward_edges[0],
            )
            for edge in forward_edges:
                if edge["id"] == main_edge["id"]:
                    continue
                recess_edge_ids.add(edge["id"])
                source_rect = positions[source_id]
                target_rect = positions[edge["to"]]
                delta_x = (target_rect[0] + target_rect[2] / 2) - (source_rect[0] + source_rect[2] / 2)
                target_sides[edge["id"]] = "left" if abs(delta_x) <= 0.35 else "top"

    shared_branch_edge_group = {}
    for group in spec.get("layout", {}).get("sharedBranches", []):
        for edge_id in group["edgeIds"]:
            shared_branch_edge_group[edge_id] = group
            target_sides[edge_id] = "top"
    shared_branch_edge_ids = set(shared_branch_edge_group)

    for edge in routing_edges:
        source = positions[edge["from"]]
        target = positions[edge["to"]]
        source_type = node_types.get(edge["from"])
        if kinds[edge["id"]] == "adjacent" and (source_type == "decision" or len(outgoing[edge["from"]]) > 1) and edge["id"] not in bus_edge_ids and edge["id"] not in recess_edge_ids and edge["id"] not in shared_branch_edge_ids:
            target_sides[edge["id"]] = "top" if direction == "TB" else "left"
        elif direction == "LR" and source_type == "decision" and kinds[edge["id"]] == "skip" and str(edge.get("label", "")).strip().lower() in {"是", "yes", "y", "true", "通过"}:
            target_sides[edge["id"]] = "bottom" if node_types.get(edge["to"]) in {"process", "subprocess"} else "top"
        elif layer_index[edge["to"]] == layer_index[edge["from"]]:
            if direction == "TB":
                target_sides[edge["id"]] = "left" if target[0] > source[0] else "right"
            else:
                target_sides[edge["id"]] = "top" if target[1] > source[1] else "bottom"

    for edge_id, side in spec.get("layout", {}).get("targetPorts", {}).items():
        target_sides[edge_id] = side

    target_groups = defaultdict(list)
    for edge in routing_edges:
        target_groups[(edge["to"], target_sides[edge["id"]])].append(edge)
    target_ports = {}
    for (target_id, side), target_edges in target_groups.items():
        target_rect = positions[target_id]
        port, merge = node_port(target_rect, side, 0.5)
        for edge in target_edges:
            target_ports[edge["id"]] = (port, merge)

    min_left = min(x for x, _y, _width, _height in positions.values())
    min_top = min(y for _x, y, _width, _height in positions.values())
    max_right = max(x + width for x, _y, width, _height in positions.values())
    max_bottom = max(y + height for _x, y, _width, height in positions.values())
    routes = []
    used_segments = set()
    used_geometry = []
    channel_counter = 0

    for source_id in outgoing:
        source_edges = outgoing[source_id]
        sx, sy, sw, sh = positions[source_id]
        source_depth = layer_index[source_id]
        forward_depths = [layer_index[edge["to"]] for edge in source_edges if layer_index[edge["to"]] > source_depth]
        if direction == "TB":
            source_port = (sx + sw / 2, sy + sh)
            if forward_depths:
                nearest_depth = min(forward_depths)
                fork_y = (layer_bounds[source_depth][1] + layer_bounds[nearest_depth][0]) / 2
            else:
                fork_y = sy + sh + 0.3
            fork = (source_port[0], fork_y)
        else:
            source_port = (sx + sw, sy + sh / 2)
            if forward_depths:
                nearest_depth = min(forward_depths)
                fork_x = (layer_bounds[source_depth][1] + layer_bounds[nearest_depth][0]) / 2
            else:
                fork_x = sx + sw + 0.3
            fork = (fork_x, source_port[1])
        trunk = [source_port, fork]
        used_segments.add(segment_key(trunk[0], trunk[1]))
        used_geometry.append((trunk[0], trunk[1]))

        decision_sides = {}
        if node_types.get(source_id) == "decision" and len(source_edges) > 1:
            positive_labels = {"是", "yes", "y", "true", "通过"}
            negative_labels = {"否", "不通过", "no", "n", "false"}
            used_sides = set()
            source_center = (sx + sw / 2, sy + sh / 2)
            forced_ports = spec.get("layout", {}).get("decisionPorts", {})
            scored = []
            for edge in source_edges:
                target_rect = positions[edge["to"]]
                target_center = (target_rect[0] + target_rect[2] / 2, target_rect[1] + target_rect[3] / 2)
                delta_x = target_center[0] - source_center[0]
                delta_y = target_center[1] - source_center[1]
                target_side = target_sides[edge["id"]]
                if direction == "TB":
                    if target_side == "left":
                        preferred = "left"
                    elif target_side == "right":
                        preferred = "right"
                    elif abs(delta_x) > 0.2:
                        preferred = "right" if delta_x > 0 else "left"
                    else:
                        preferred = "bottom" if delta_y > 0 else "top"
                    candidates = (preferred, "bottom", "right", "left", "top")
                    priority = 0 if preferred == "bottom" else 1
                else:
                    label = str(edge.get("label", "")).strip().lower()
                    is_positive = label in {"是", "yes", "y", "true", "通过"}
                    if kinds[edge["id"]] == "skip" and is_positive:
                        if node_types.get(edge["to"]) in {"process", "subprocess"}:
                            preferred = "bottom"
                            candidates = ("bottom", "right", "top", "left")
                        else:
                            preferred = "top"
                            candidates = ("top", "right", "bottom", "left")
                        priority = 0
                    else:
                        if target_side == "top":
                            preferred = "bottom"
                        elif target_side == "bottom":
                            preferred = "top"
                        elif abs(delta_y) > 0.2:
                            preferred = "bottom" if delta_y > 0 else "top"
                        else:
                            preferred = "right" if delta_x > 0 else "left"
                        candidates = (preferred, "right", "bottom", "top", "left")
                        priority = 0 if preferred == "right" else 1
                if edge["id"] in forced_ports:
                    forced = forced_ports[edge["id"]]
                    candidates = (forced, *(candidate for candidate in candidates if candidate != forced))
                    priority = -1
                scored.append((priority, edge, candidates))
            for _priority, edge, candidates in sorted(scored, key=lambda item: item[0]):
                side = next(candidate for candidate in candidates if candidate not in used_sides)
                decision_sides[edge["id"]] = side
                used_sides.add(side)

        for edge in source_edges:
            kind = kinds[edge["id"]]
            in_side = target_sides[edge["id"]]
            target_port, target_merge = target_ports[edge["id"]]
            path = None
            points = None
            label_point = None
            if edge["id"] in shared_branch_edge_group:
                group = shared_branch_edge_group[edge["id"]]
                edge_start = decision_source_port(positions[source_id], group.get("side", "left"))
                fork_x = target_port[0]
                points = simplify_points([edge_start, (fork_x, edge_start[1]), (fork_x, target_port[1]), target_port])
                label_point = (fork_x, edge_start[1])
            elif edge["id"] in bus_edge_ids:
                edge_start = decision_source_port(positions[source_id], "right")
                bus_x = positions[bus["target"]][0] - 0.35
                route_start = (edge_start[0] + 0.16, edge_start[1])
                bus_merge = (bus_x, edge_start[1])
                path = astar_orthogonal_route(route_start, bus_merge, positions, set(), used_geometry)
                if path:
                    points = simplify_points([edge_start, *path, (bus_x, target_port[1]), target_port])
                else:
                    points = simplify_points([edge_start, bus_merge, (bus_x, target_port[1]), target_port])
            elif edge["id"] in recess_edge_ids:
                edge_start = decision_source_port(positions[source_id], "left")
                channel_x = min(x for x, _y, _width, _height in positions.values()) - (0.35 + 0.22 * channel_counter)
                channel_counter += 1
                if in_side == "left":
                    points = simplify_points([edge_start, (channel_x, edge_start[1]), (channel_x, target_port[1]), target_port])
                else:
                    approach_y = target_port[1] - 0.25
                    points = simplify_points([edge_start, (channel_x, edge_start[1]), (channel_x, approach_y), (target_port[0], approach_y), target_port])
            else:
                if direction == "TB" and in_side in {"left", "right"}:
                    expected_source_side = "left" if in_side == "right" else "right"
                    if edge["id"] not in decision_sides or decision_sides[edge["id"]] == expected_source_side:
                        points = simple_horizontal_route(positions[source_id], positions[edge["to"]], in_side, positions, source_id, edge["to"])
                    if points is None:
                        points = simple_side_entry_route(source_port, target_port, positions, source_id, edge["to"], in_side)
                if points is None:
                    if edge["id"] in decision_sides:
                        edge_start = decision_source_port(positions[source_id], decision_sides[edge["id"]])
                        edge_fork = edge_start
                        prefix = [edge_start]
                    else:
                        edge_start = source_port
                        edge_fork = fork
                        prefix = trunk
                    if kind == "adjacent" and in_side in {"top", "left"}:
                        if direction == "TB":
                            branch = [target_merge] if abs(target_merge[0] - edge_fork[0]) < EPS else [(target_merge[0], edge_fork[1]), target_merge]
                        else:
                            branch = [target_merge] if abs(target_merge[1] - edge_fork[1]) < EPS else [(edge_fork[0], target_merge[1]), target_merge]
                        points = merge_points(prefix, branch, [target_port])
                    else:
                        path = astar_orthogonal_route(edge_fork, target_merge, positions, used_segments, used_geometry)
                        if path:
                            points = merge_points(prefix, simplify_points(path), [target_port])
                    if path is None and not (kind == "adjacent" and in_side in {"top", "left"}):
                        channel_index = channel_counter
                        channel_counter += 1
                        points = merge_points(prefix, choose_clear_channel(edge_fork, target_merge, in_side, positions, channel_index, (edge["from"], edge["to"])), [target_port])
            routes.append({"edge": edge, "points": points, "kind": kind, "label_point": label_point})
            for first, second in zip(points, points[1:]):
                used_segments.add(segment_key(first, second))
                used_geometry.append((first, second))

    routes.sort(key=lambda route: edge_order[route["edge"]["id"]])
    return routes


def rects_overlap(first, second, padding=0.0):
    return not (
        first[0] + first[2] + padding <= second[0]
        or second[0] + second[2] + padding <= first[0]
        or first[1] + first[3] + padding <= second[1]
        or second[1] + second[3] + padding <= first[1]
    )


def segment_intersects_rect(start, end, rect, shrink=0.01):
    left, top, width, height = rect
    left += shrink
    top += shrink
    right = left + width - 2 * shrink
    bottom = top + height - 2 * shrink
    x1, y1 = start
    x2, y2 = end
    if abs(x1 - x2) < EPS:
        return left < x1 < right and min(y1, y2) < bottom and max(y1, y2) > top
    if abs(y1 - y2) < EPS:
        return top < y1 < bottom and min(x1, x2) < right and max(x1, x2) > left
    return False


def segments_overlap(first_start, first_end, second_start, second_end):
    first_horizontal = abs(first_start[1] - first_end[1]) < EPS
    second_horizontal = abs(second_start[1] - second_end[1]) < EPS
    if first_horizontal != second_horizontal:
        return False
    if first_horizontal:
        if abs(first_start[1] - second_start[1]) >= EPS:
            return False
        first_range = sorted((first_start[0], first_end[0]))
        second_range = sorted((second_start[0], second_end[0]))
    else:
        if abs(first_start[0] - second_start[0]) >= EPS:
            return False
        first_range = sorted((first_start[1], first_end[1]))
        second_range = sorted((second_start[1], second_end[1]))
    return min(first_range[1], second_range[1]) - max(first_range[0], second_range[0]) > 0.01


def label_candidates(route, font, direction):
    if route.get("label_point") is not None:
        anchor_x, anchor_y = route["label_point"]
        return [
            (anchor_x + dx, anchor_y + dy)
            for dx, dy in [
                (0.0, -0.28), (0.0, 0.28), (-0.42, 0.0), (0.42, 0.0),
                (-0.62, -0.28), (0.62, -0.28), (-0.62, 0.28), (0.62, 0.28),
            ]
        ]
    candidates = []
    points = route["points"]
    for start, end in zip(points, points[1:]):
        for fraction in (0.25, 0.5, 0.75):
            x = start[0] + (end[0] - start[0]) * fraction
            y = start[1] + (end[1] - start[1]) * fraction
            horizontal = abs(start[1] - end[1]) < EPS
            if horizontal:
                candidates.extend([(x, y - 0.28), (x, y + 0.28), (x, y - 0.48), (x, y + 0.48), (x, y - 0.68), (x, y + 0.68), (x, y - 0.9), (x, y + 0.9), (x, y - 1.15), (x, y + 1.15)])
            else:
                candidates.extend([(x - 0.42, y), (x + 0.42, y), (x - 0.62, y), (x + 0.62, y), (x - 0.82, y), (x + 0.82, y), (x - 1.05, y), (x + 1.05, y)])
    if direction == "TB":
        candidates.sort(key=lambda point: abs(point[1] - points[0][1]) + abs(point[0] - points[0][0]))
    else:
        candidates.sort(key=lambda point: abs(point[0] - points[0][0]) + abs(point[1] - points[0][1]))
    return candidates


def place_labels(spec, routes, positions, font_size, font_family):
    font = load_font(font_family, font_size)
    labels = []
    occupied = []
    node_rects = [(positions[node["id"]], node["id"]) for node in spec["nodes"]]
    route_segments = []
    for route in routes:
        for start, end in zip(route["points"], route["points"][1:]):
            route_segments.append((start, end, route["edge"]["id"]))
    for route in routes:
        edge = route["edge"]
        if not edge.get("label"):
            continue
        width = max(0.42, text_width(str(edge["label"]), font) + 0.16)
        height = max(0.26, line_height(font) + 0.1)
        chosen = None
        for x, y in label_candidates(route, font, spec["direction"]):
            rect = (x - width / 2, y - height / 2, width, height)
            if any(rects_overlap(rect, node_rect, 0.02) for node_rect, _node_id in node_rects):
                continue
            if any(rects_overlap(rect, previous, 0.02) for previous in occupied):
                continue
            if any(segment_intersects_rect(start, end, rect, 0.0) for start, end, _edge_id in route_segments):
                continue
            chosen = rect
            break
        if chosen is None:
            x, y = label_candidates(route, font, spec["direction"])[0]
            chosen = (x - width / 2, y - height / 2, width, height)
        occupied.append(chosen)
        labels.append({"edge_id": edge["id"], "text": str(edge["label"]), "rect": chosen})
    return labels


def bounds_for(positions, routes, labels):
    xs = []
    ys = []
    for x, y, width, height in positions.values():
        xs.extend([x, x + width])
        ys.extend([y, y + height])
    for route in routes:
        for x, y in route["points"]:
            xs.append(x)
            ys.append(y)
    for label in labels:
        x, y, width, height = label["rect"]
        xs.extend([x, x + width])
        ys.extend([y, y + height])
    return min(xs), min(ys), max(xs), max(ys)


def quality_check(plan):
    node_rects = {node["id"]: (node["x"], node["y"], node["w"], node["h"]) for node in plan["nodes"]}
    text_overflow = []
    for node in plan["nodes"]:
        if node["type"] == "decision":
            safe_width = node["w"] / 2 - node["pad_x"]
            safe_height = node["h"] / 2 - node["pad_y"]
        else:
            safe_width = node["w"] - 2 * node["pad_x"]
            safe_height = node["h"] - 2 * node["pad_y"]
        if node["text_width"] > safe_width + EPS or node["text_height"] > safe_height + EPS:
            text_overflow.append(node["id"])
    node_overlaps = []
    node_ids = list(node_rects)
    for index, first_id in enumerate(node_ids):
        for second_id in node_ids[index + 1:]:
            if rects_overlap(node_rects[first_id], node_rects[second_id], 0.01):
                node_overlaps.append([first_id, second_id])
    route_node_collisions = []
    diagonal_segments = []
    route_overlaps = []
    segments = []
    for route in plan["routes"]:
        points = route["points"]
        for start, end in zip(points, points[1:]):
            if abs(start[0] - end[0]) > EPS and abs(start[1] - end[1]) > EPS:
                diagonal_segments.append(route["edge_id"])
            segments.append((start, end, route["edge_id"]))
            for node_id, rect in node_rects.items():
                if node_id in {route["from"], route["to"]}:
                    continue
                if segment_intersects_rect(start, end, rect):
                    route_node_collisions.append([route["edge_id"], node_id])
    non_perpendicular_entries = []
    for route in plan["routes"]:
        if len(route["points"]) < 2:
            non_perpendicular_entries.append(route["edge_id"])
            continue
        start, end = route["points"][-2], route["points"][-1]
        target = node_rects[route["to"]]
        on_top = abs(end[1] - target[1]) <= EPS
        on_bottom = abs(end[1] - (target[1] + target[3])) <= EPS
        on_left = abs(end[0] - target[0]) <= EPS
        on_right = abs(end[0] - (target[0] + target[2])) <= EPS
        if on_top or on_bottom:
            if abs(start[0] - end[0]) > EPS:
                non_perpendicular_entries.append(route["edge_id"])
        elif on_left or on_right:
            if abs(start[1] - end[1]) > EPS:
                non_perpendicular_entries.append(route["edge_id"])
        else:
            non_perpendicular_entries.append(route["edge_id"])
    route_crossings = []
    for index, first in enumerate(segments):
        for second in segments[index + 1:]:
            if first[2] == second[2]:
                continue
            if segments_overlap(first[0], first[1], second[0], second[1]):
                route_overlaps.append([first[2], second[2]])
            if segments_cross(first[0], first[1], second[0], second[1]):
                route_crossings.append([first[2], second[2]])
    label_collisions = []
    for label in plan["labels"]:
        rect = label["rect"]
        for node_id, node_rect in node_rects.items():
            if rects_overlap(rect, node_rect, 0.01):
                label_collisions.append([label["edge_id"], node_id])
        for other in plan["labels"]:
            if other["edge_id"] <= label["edge_id"]:
                continue
            if rects_overlap(rect, other["rect"], 0.01):
                label_collisions.append([label["edge_id"], other["edge_id"]])
        for start, end, edge_id in segments:
            if segment_intersects_rect(start, end, rect, 0.0):
                label_collisions.append([label["edge_id"], edge_id])
    out_of_bounds = []
    for node in plan["nodes"]:
        if node["x"] < -EPS or node["y"] < TITLE_AREA - EPS or node["x"] + node["w"] > plan["slide_width"] + EPS or node["y"] + node["h"] > plan["slide_height"] - BOTTOM_MARGIN + EPS:
            out_of_bounds.append(node["id"])
    for route in plan["routes"]:
        if any(x < -EPS or x > plan["slide_width"] + EPS or y < TITLE_AREA - EPS or y > plan["slide_height"] - BOTTOM_MARGIN + EPS for x, y in route["points"]):
            out_of_bounds.append(route["edge_id"])
    for label in plan["labels"]:
        x, y, width, height = label["rect"]
        if x < -EPS or y < TITLE_AREA - EPS or x + width > plan["slide_width"] + EPS or y + height > plan["slide_height"] - BOTTOM_MARGIN + EPS:
            out_of_bounds.append(label["edge_id"])
    title_overflow = []
    if plan.get("title_text_width", 0) > plan.get("title_available_width", float("inf")) + EPS:
        title_overflow.append(plan.get("title", "title"))
    quality = {
        "title_overflow": title_overflow,
        "text_overflow": sorted(set(text_overflow)),
        "node_overlaps": node_overlaps,
        "route_node_collisions": route_node_collisions,
        "route_overlaps": route_overlaps,
        "route_crossings": route_crossings,
        "non_perpendicular_entries": sorted(set(non_perpendicular_entries)),
        "label_collisions": label_collisions,
        "diagonal_segments": sorted(set(diagonal_segments)),
        "out_of_bounds": sorted(set(out_of_bounds)),
    }
    blocking_keys = [
        "title_overflow",
        "text_overflow",
        "node_overlaps",
        "route_node_collisions",
        "non_perpendicular_entries",
        "label_collisions",
        "diagonal_segments",
        "out_of_bounds",
    ]
    quality["blocking_keys"] = blocking_keys
    quality["soft_keys"] = ["route_overlaps", "route_crossings"]
    quality["ok"] = not any(quality[key] for key in blocking_keys)
    return quality


def plan_presentation(spec):
    base_font = int(spec.get("style", {}).get("fontSize", 18))
    font_family = spec.get("style", {}).get("fontFamily", "Microsoft YaHei")
    node_metrics, positions, layer_index, layer_bounds = layout_natural(spec, base_font)
    routes = assign_routes(spec, positions, layer_index, layer_bounds)
    labels = place_labels(spec, routes, positions, base_font, font_family)
    min_x, min_y, max_x, max_y = bounds_for(positions, routes, labels)
    content_width = max_x - min_x
    content_height = max_y - min_y
    fit_scale = min(1.0, (STANDARD_SLIDE[0] - 2 * SIDE_MARGIN) / content_width, (STANDARD_SLIDE[1] - TITLE_AREA - BOTTOM_MARGIN) / content_height)
    if base_font * fit_scale >= MIN_FONT_SIZE:
        scale = fit_scale
        slide_width, slide_height = STANDARD_SLIDE
    else:
        scale = MIN_FONT_SIZE / base_font
        slide_width = round(content_width * scale + 2 * SIDE_MARGIN + 0.05, 1)
        slide_height = round(content_height * scale + TITLE_AREA + BOTTOM_MARGIN + 0.05, 1)
    x_offset = SIDE_MARGIN - min_x * scale
    y_offset = TITLE_AREA - min_y * scale
    font_size = base_font * scale
    nodes = []
    for node in spec["nodes"]:
        x, y, width, height = positions[node["id"]]
        metrics = node_metrics[node["id"]]
        nodes.append({
            "id": node["id"],
            "type": node["type"],
            "label": node["label"],
            "lines": metrics["lines"],
            "x": x * scale + x_offset,
            "y": y * scale + y_offset,
            "w": width * scale,
            "h": height * scale,
            "text_width": metrics["text_width"] * scale,
            "text_height": metrics["text_height"] * scale,
            "pad_x": TEXT_PAD_X * scale,
            "pad_y": TEXT_PAD_Y * scale,
            "font_size": font_size,
        })
    scaled_routes = []
    for route in routes:
        scaled_routes.append({
            "edge_id": route["edge"]["id"],
            "from": route["edge"]["from"],
            "to": route["edge"]["to"],
            "kind": route["kind"],
            "dashed": route["edge"].get("style") == "dashed",
            "points": [(x * scale + x_offset, y * scale + y_offset) for x, y in route["points"]],
        })
    scaled_labels = []
    for label in labels:
        x, y, width, height = label["rect"]
        scaled_labels.append({
            "edge_id": label["edge_id"],
            "text": label["text"],
            "rect": (x * scale + x_offset, y * scale + y_offset, width * scale, height * scale),
            "font_size": max(9, font_size - 4),
        })
    title = spec.get("title", "流程图")
    title_available_width = slide_width - 2 * SIDE_MARGIN
    title_font_size = 24.0
    title_text_width = text_width(title, load_font(font_family, title_font_size))
    if title_text_width > title_available_width:
        title_font_size = max(12.0, title_font_size * (title_available_width * 0.96) / title_text_width)
        title_text_width = text_width(title, load_font(font_family, title_font_size))
    plan = {
        "title": title,
        "title_font_size": title_font_size,
        "title_text_width": title_text_width,
        "title_available_width": title_available_width,
        "slide_width": slide_width,
        "slide_height": slide_height,
        "font_size": font_size,
        "nodes": nodes,
        "routes": scaled_routes,
        "labels": scaled_labels,
    }
    plan["quality"] = quality_check(plan)
    return plan


def set_arrowhead(connector, enabled=True):
    line = connector.line
    line.color.rgb = BLACK
    line.width = Pt(1.4)
    ln = line._get_or_add_ln()
    for child in list(ln):
        if child.tag.endswith("tailEnd"):
            ln.remove(child)
    if not enabled:
        return
    tail = OxmlElement("a:tailEnd")
    tail.set("type", "triangle")
    tail.set("w", "sm")
    tail.set("len", "sm")
    ln.append(tail)


def style_text_frame(text_frame, font_size, bold=False):
    text_frame.word_wrap = True
    text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    text_frame.margin_left = Inches(0.03)
    text_frame.margin_right = Inches(0.03)
    text_frame.margin_top = Inches(0.02)
    text_frame.margin_bottom = Inches(0.02)
    for paragraph in text_frame.paragraphs:
        paragraph.alignment = PP_ALIGN.CENTER
        for run in paragraph.runs:
            run.font.name = "Microsoft YaHei"
            run.font.size = Pt(font_size)
            run.font.bold = bold
            run.font.color.rgb = BLACK


def render_plan(plan, output):
    presentation = Presentation()
    presentation.slide_width = Inches(plan["slide_width"])
    presentation.slide_height = Inches(plan["slide_height"])
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    for node in plan["nodes"]:
        shape = slide.shapes.add_shape(SHAPES[node["type"]], Inches(node["x"]), Inches(node["y"]), Inches(node["w"]), Inches(node["h"]))
        shape.fill.solid()
        shape.fill.fore_color.rgb = WHITE
        shape.line.color.rgb = BLACK
        shape.line.width = Pt(1.4)
        shape.text = "\n".join(node["lines"])
        style_text_frame(shape.text_frame, node["font_size"])
    for route in plan["routes"]:
        points = simplify_points(route["points"])
        builder = slide.shapes.build_freeform(
            int(round(points[0][0] * 914400)),
            int(round(points[0][1] * 914400)),
            scale=1.0,
        )
        builder.add_line_segments(
            [(int(round(x * 914400)), int(round(y * 914400))) for x, y in points[1:]],
            close=False,
        )
        connector = builder.convert_to_shape()
        connector.name = f"edge:{route['edge_id']}"
        connector.fill.background()
        set_arrowhead(connector, True)
        if route["dashed"]:
            connector.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    for label in plan["labels"]:
        x, y, width, height = label["rect"]
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(width), Inches(height))
        box.text = label["text"]
        style_text_frame(box.text_frame, label["font_size"])
    title = slide.shapes.add_textbox(Inches(SIDE_MARGIN), Inches(0.35), Inches(plan["slide_width"] - 2 * SIDE_MARGIN), Inches(0.62))
    title.text = plan["title"]
    title.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
    for run in title.text_frame.paragraphs[0].runs:
        run.font.name = "Microsoft YaHei"
        run.font.size = Pt(plan["title_font_size"])
        run.font.bold = True
        run.font.color.rgb = BLACK
    presentation.save(output)


def build_presentation(spec, output):
    plan = plan_presentation(spec)
    if not plan["quality"]["ok"]:
        raise ValueError(f"layout quality gate failed: {json.dumps(plan['quality'], ensure_ascii=False)}")
    render_plan(plan, output)
    return plan


def main():
    if len(sys.argv) != 3:
        print("Usage: flow-to-pptx.py <flow.json> <output.pptx>", file=sys.stderr)
        return 2
    try:
        spec = load_spec(sys.argv[1])
        plan = build_presentation(spec, sys.argv[2])
    except Exception as error:
        print(f"mono-flow: {error}", file=sys.stderr)
        return 1
    print(json.dumps({
        "ok": True,
        "output": sys.argv[2],
        "nodes": len(spec["nodes"]),
        "edges": len(spec["edges"]),
        "slide_size": [plan["slide_width"], plan["slide_height"]],
        "font_size": round(plan["font_size"], 2),
        "quality": plan["quality"],
    }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
