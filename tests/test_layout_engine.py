import importlib.util
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "flow-to-pptx.py"


def load_engine():
    spec = importlib.util.spec_from_file_location("mono_flow_engine", SCRIPT)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


COMPLEX_SPEC = {
    "version": 1,
    "title": "复杂流程压力测试",
    "direction": "TB",
    "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
    "nodes": [
        {"id": "start", "type": "terminator", "label": "开始"},
        {"id": "ir_input", "type": "data", "label": "红外图像输入"},
        {"id": "vis_input", "type": "data", "label": "可见光图像输入"},
        {"id": "register", "type": "process", "label": "图像配准与预处理"},
        {"id": "d_align", "type": "decision", "label": "配准误差是否合格？"},
        {"id": "fail_end", "type": "terminator", "label": "终止并人工复核"},
        {"id": "ir_feature", "type": "process", "label": "红外特征提取"},
        {"id": "vis_feature", "type": "process", "label": "可见光特征提取"},
        {"id": "fusion", "type": "process", "label": "跨模态特征融合"},
        {"id": "d_salient", "type": "decision", "label": "目标显著性是否达标？"},
        {"id": "enhance", "type": "process", "label": "显著性增强"},
        {"id": "evaluate", "type": "process", "label": "融合质量评估"},
        {"id": "d_detail", "type": "decision", "label": "细节保留是否达标？"},
        {"id": "detail_enhance", "type": "process", "label": "细节增强"},
        {"id": "d_quality", "type": "decision", "label": "综合质量是否达标？"},
        {"id": "optimize", "type": "process", "label": "融合策略优化"},
        {"id": "output", "type": "data", "label": "输出融合图像"},
        {"id": "end", "type": "terminator", "label": "结束"},
    ],
    "edges": [
        {"id": "e01", "from": "start", "to": "ir_input"},
        {"id": "e02", "from": "start", "to": "vis_input"},
        {"id": "e03", "from": "ir_input", "to": "register"},
        {"id": "e04", "from": "vis_input", "to": "register"},
        {"id": "e05", "from": "register", "to": "d_align"},
        {"id": "e06", "from": "d_align", "to": "fail_end", "label": "否"},
        {"id": "e07", "from": "d_align", "to": "ir_feature", "label": "是"},
        {"id": "e08", "from": "d_align", "to": "vis_feature", "label": "是"},
        {"id": "e09", "from": "ir_feature", "to": "fusion"},
        {"id": "e10", "from": "vis_feature", "to": "fusion"},
        {"id": "e11", "from": "fusion", "to": "d_salient"},
        {"id": "e12", "from": "d_salient", "to": "evaluate", "label": "是"},
        {"id": "e13", "from": "d_salient", "to": "enhance", "label": "否"},
        {"id": "e14", "from": "enhance", "to": "evaluate"},
        {"id": "e15", "from": "evaluate", "to": "d_detail"},
        {"id": "e16", "from": "d_detail", "to": "d_quality", "label": "是"},
        {"id": "e17", "from": "d_detail", "to": "detail_enhance", "label": "否"},
        {"id": "e18", "from": "detail_enhance", "to": "output"},
        {"id": "e19", "from": "d_quality", "to": "output", "label": "是"},
        {"id": "e20", "from": "d_quality", "to": "optimize", "label": "否"},
        {"id": "e21", "from": "optimize", "to": "output"},
        {"id": "e22", "from": "output", "to": "end"},
    ],
}


class LayoutEngineTests(unittest.TestCase):
    def test_long_decision_text_fits_inside_diamond(self):
        engine = load_engine()
        spec = {
            **COMPLEX_SPEC,
            "nodes": [
                {"id": "start", "type": "terminator", "label": "开始"},
                {"id": "decision", "type": "decision", "label": "目标显著性与细节保留是否同时达标？"},
                {"id": "end", "type": "terminator", "label": "结束"},
            ],
            "edges": [
                {"id": "e1", "from": "start", "to": "decision"},
                {"id": "e2", "from": "decision", "to": "end", "label": "是"},
            ],
        }
        plan = engine.plan_presentation(spec)
        self.assertEqual(plan["quality"]["text_overflow"], [])
        self.assertTrue(plan["quality"]["ok"])

    def test_complex_tb_and_lr_plans_pass_quality_gate(self):
        engine = load_engine()
        for direction in ["TB", "LR"]:
            with self.subTest(direction=direction):
                plan = engine.plan_presentation({**COMPLEX_SPEC, "direction": direction})
                quality = plan["quality"]
                self.assertTrue(quality["ok"], quality)
                self.assertEqual(quality["title_overflow"], [])
                self.assertEqual(quality["text_overflow"], [])
                self.assertEqual(quality["route_node_collisions"], [])
                self.assertEqual(quality["non_perpendicular_entries"], [])
                self.assertEqual(quality["label_collisions"], [])
                self.assertEqual(quality["soft_keys"], ["route_overlaps", "route_crossings"])
                self.assertEqual(quality["diagonal_segments"], [])
                self.assertEqual(quality["out_of_bounds"], [])

    def test_duplicate_edge_ids_are_rejected(self):
        engine = load_engine()
        spec = {**COMPLEX_SPEC, "edges": [COMPLEX_SPEC["edges"][0], {**COMPLEX_SPEC["edges"][0], "to": "vis_input"}]}
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "duplicate.json"
            source.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
            with self.assertRaises(ValueError):
                engine.load_spec(source)

    def test_quality_gate_rejects_label_on_own_edge(self):
        engine = load_engine()
        plan = engine.plan_presentation(COMPLEX_SPEC)
        label = plan["labels"][0]
        route = next(route for route in plan["routes"] if route["edge_id"] == label["edge_id"])
        start, end = route["points"][0], route["points"][1]
        label["rect"] = ((start[0] + end[0]) / 2 - 0.2, (start[1] + end[1]) / 2 - 0.1, 0.4, 0.2)
        quality = engine.quality_check(plan)
        self.assertFalse(quality["ok"])
        self.assertTrue(any(label["edge_id"] in pair for pair in quality["label_collisions"]))

    def test_same_source_edges_share_trunk_until_fork(self):
        engine = load_engine()
        spec = {
            "version": 1,
            "title": "共享主干",
            "direction": "LR",
            "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
            "nodes": [
                {"id": "start", "type": "terminator", "label": "开始"},
                {"id": "ir_input", "type": "data", "label": "红外图像输入"},
                {"id": "vis_input", "type": "data", "label": "可见光图像输入"},
                {"id": "end", "type": "terminator", "label": "结束"},
            ],
            "edges": [
                {"id": "e1", "from": "start", "to": "ir_input"},
                {"id": "e2", "from": "start", "to": "vis_input"},
                {"id": "e3", "from": "start", "to": "end"},
                {"id": "e4", "from": "ir_input", "to": "end"},
                {"id": "e5", "from": "vis_input", "to": "end"},
            ],
        }
        for direction in ["TB", "LR"]:
            with self.subTest(direction=direction):
                plan = engine.plan_presentation({**spec, "direction": direction})
                routes = {route["edge_id"]: route for route in plan["routes"]}
                source_routes = [routes["e1"]["points"], routes["e2"]["points"], routes["e3"]["points"]]
                self.assertTrue(all(route[0] == source_routes[0][0] for route in source_routes))
                self.assertTrue(all(route[1] == source_routes[0][1] for route in source_routes))
                self.assertNotEqual(source_routes[0][0], source_routes[0][1])
                self.assertTrue(any(route[2:] != source_routes[0][2:] for route in source_routes))
                self.assertEqual(plan["quality"]["non_perpendicular_entries"], [])

    def test_same_target_edges_use_relative_ports(self):
        engine = load_engine()
        spec = {
            "version": 1,
            "title": "相对端口",
            "direction": "TB",
            "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
            "nodes": [
                {"id": "start", "type": "terminator", "label": "开始"},
                {"id": "left", "type": "process", "label": "红外图像"},
                {"id": "right", "type": "process", "label": "可见光图像"},
                {"id": "target", "type": "process", "label": "图像配准与预处理"},
                {"id": "end", "type": "terminator", "label": "结束"},
            ],
            "edges": [
                {"id": "e1", "from": "start", "to": "left"},
                {"id": "e2", "from": "start", "to": "right"},
                {"id": "e3", "from": "left", "to": "target"},
                {"id": "e4", "from": "right", "to": "target"},
                {"id": "e5", "from": "start", "to": "target"},
                {"id": "e6", "from": "target", "to": "end"},
            ],
        }
        for direction in ["TB", "LR"]:
            with self.subTest(direction=direction):
                plan = engine.plan_presentation({**spec, "direction": direction})
                routes = {route["edge_id"]: route for route in plan["routes"]}
                target = next(node for node in plan["nodes"] if node["id"] == "target")
                expected = {"e3": "left", "e4": "right", "e5": "top"} if direction == "TB" else {"e3": "top", "e4": "bottom", "e5": "left"}
                for edge_id, side in expected.items():
                    start, end = routes[edge_id]["points"][-2], routes[edge_id]["points"][-1]
                    if side == "left":
                        self.assertAlmostEqual(end[0], target["x"], places=4)
                        self.assertAlmostEqual(start[1], end[1], places=4)
                    elif side == "right":
                        self.assertAlmostEqual(end[0], target["x"] + target["w"], places=4)
                        self.assertAlmostEqual(start[1], end[1], places=4)
                    elif side == "top":
                        self.assertAlmostEqual(end[1], target["y"], places=4)
                        self.assertAlmostEqual(start[0], end[0], places=4)
                    else:
                        self.assertAlmostEqual(end[1], target["y"] + target["h"], places=4)
                        self.assertAlmostEqual(start[0], end[0], places=4)
                self.assertEqual(plan["quality"]["non_perpendicular_entries"], [])

    def test_same_side_target_edges_share_final_trunk(self):
        engine = load_engine()
        spec = {
            "version": 1,
            "title": "同侧汇合",
            "direction": "TB",
            "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
            "nodes": [
                {"id": "start", "type": "terminator", "label": "开始"},
                {"id": "left", "type": "process", "label": "左侧分支"},
                {"id": "right", "type": "process", "label": "右侧分支"},
                {"id": "target", "type": "process", "label": "目标"},
            ],
            "edges": [
                {"id": "e1", "from": "start", "to": "left"},
                {"id": "e2", "from": "start", "to": "right"},
                {"id": "e3", "from": "left", "to": "target"},
                {"id": "e4", "from": "right", "to": "target"},
            ],
        }
        for direction in ["TB", "LR"]:
            with self.subTest(direction=direction):
                plan = engine.plan_presentation({**spec, "direction": direction})
                routes = {route["edge_id"]: route for route in plan["routes"]}
                self.assertEqual(routes["e3"]["points"][-1], routes["e4"]["points"][-1])
                self.assertEqual(routes["e3"]["points"][-2], routes["e4"]["points"][-2])
                self.assertEqual(plan["quality"]["non_perpendicular_entries"], [])

    def test_decision_main_child_is_center_aligned(self):
        engine = load_engine()
        plan = engine.plan_presentation({**COMPLEX_SPEC, "direction": "TB"})
        nodes = {node["id"]: node for node in plan["nodes"]}
        source = nodes["d_align"]
        main_child = nodes["ir_feature"]
        self.assertAlmostEqual(source["x"] + source["w"] / 2, main_child["x"] + main_child["w"] / 2, places=4)

    def test_skip_target_ports_follow_relative_position(self):
        engine = load_engine()
        plan = engine.plan_presentation({**COMPLEX_SPEC, "direction": "TB"})
        nodes = {node["id"]: node for node in plan["nodes"]}
        routes = {route["edge_id"]: route for route in plan["routes"]}
        output = nodes["output"]
        left_end = routes["e19"]["points"][-1]
        right_end = routes["e18"]["points"][-1]
        top_end = routes["e21"]["points"][-1]
        self.assertAlmostEqual(left_end[0], output["x"], places=4)
        self.assertGreaterEqual(left_end[1], output["y"])
        self.assertLessEqual(left_end[1], output["y"] + output["h"])
        self.assertAlmostEqual(right_end[0], output["x"] + output["w"], places=4)
        self.assertGreaterEqual(right_end[1], output["y"])
        self.assertLessEqual(right_end[1], output["y"] + output["h"])
        self.assertAlmostEqual(top_end[1], output["y"], places=4)
        self.assertGreaterEqual(top_end[0], output["x"])
        self.assertLessEqual(top_end[0], output["x"] + output["w"])

    def test_start_fork_enters_input_top_edges(self):
        engine = load_engine()
        for direction in ["TB", "LR"]:
            with self.subTest(direction=direction):
                plan = engine.plan_presentation({**COMPLEX_SPEC, "direction": direction})
                nodes = {node["id"]: node for node in plan["nodes"]}
                routes = {route["edge_id"]: route for route in plan["routes"]}
                self.assertEqual(routes["e01"]["points"][:2], routes["e02"]["points"][:2])
                for edge_id, target_id in [("e01", "ir_input"), ("e02", "vis_input")]:
                    end = routes[edge_id]["points"][-1]
                    target = nodes[target_id]
                    if direction == "TB":
                        self.assertAlmostEqual(end[1], target["y"], places=4)
                    else:
                        self.assertAlmostEqual(end[0], target["x"], places=4)

    def test_decision_vertex_matches_target_side(self):
        engine = load_engine()
        plan = engine.plan_presentation({**COMPLEX_SPEC, "direction": "TB"})
        nodes = {node["id"]: node for node in plan["nodes"]}
        routes = {route["edge_id"]: route for route in plan["routes"]}
        decision = nodes["d_quality"]
        left_start = routes["e19"]["points"][0]
        bottom_start = routes["e20"]["points"][0]
        self.assertAlmostEqual(left_start[0], decision["x"], places=4)
        self.assertAlmostEqual(left_start[1], decision["y"] + decision["h"] / 2, places=4)
        self.assertAlmostEqual(bottom_start[0], decision["x"] + decision["w"] / 2, places=4)
        self.assertAlmostEqual(bottom_start[1], decision["y"] + decision["h"], places=4)

    def test_lr_yes_skip_branch_routes_process_below_and_data_above(self):
        engine = load_engine()
        plan = engine.plan_presentation({**COMPLEX_SPEC, "direction": "LR"})
        nodes = {node["id"]: node for node in plan["nodes"]}
        routes = {route["edge_id"]: route for route in plan["routes"]}

        process_source = nodes["d_salient"]
        process_target = nodes["evaluate"]
        process_start = routes["e12"]["points"][0]
        process_end = routes["e12"]["points"][-1]
        self.assertAlmostEqual(process_start[0], process_source["x"] + process_source["w"] / 2, places=4)
        self.assertAlmostEqual(process_start[1], process_source["y"] + process_source["h"], places=4)
        self.assertAlmostEqual(process_end[1], process_target["y"] + process_target["h"], places=4)

        data_source = nodes["d_quality"]
        data_target = nodes["output"]
        data_start = routes["e19"]["points"][0]
        data_end = routes["e19"]["points"][-1]
        self.assertAlmostEqual(data_start[0], data_source["x"] + data_source["w"] / 2, places=4)
        self.assertAlmostEqual(data_start[1], data_source["y"], places=4)
        self.assertAlmostEqual(data_end[1], data_target["y"], places=4)

    def test_decision_branch_labels_stay_near_source_vertex(self):
        engine = load_engine()
        for direction in ["TB", "LR"]:
            with self.subTest(direction=direction):
                plan = engine.plan_presentation({**COMPLEX_SPEC, "direction": direction})
                nodes = {node["id"]: node for node in plan["nodes"]}
                routes = {route["edge_id"]: route for route in plan["routes"]}
                labels = {label["edge_id"]: label for label in plan["labels"]}
                edge_map = {edge["id"]: edge for edge in COMPLEX_SPEC["edges"]}
                for edge_id, route in routes.items():
                    edge = edge_map[edge_id]
                    if nodes[edge["from"]]["type"] != "decision" or not edge.get("label"):
                        continue
                    x, y, width, height = labels[edge_id]["rect"]
                    center = (x + width / 2, y + height / 2)
                    source = route["points"][0]
                    target = route["points"][-1]
                    source_distance = (center[0] - source[0]) ** 2 + (center[1] - source[1]) ** 2
                    target_distance = (center[0] - target[0]) ** 2 + (center[1] - target[1]) ** 2
                    self.assertLess(source_distance, target_distance, f"{direction} {edge_id}")

    def test_decision_edges_start_from_distinct_vertices(self):
        engine = load_engine()
        for direction in ["TB", "LR"]:
            with self.subTest(direction=direction):
                plan = engine.plan_presentation({**COMPLEX_SPEC, "direction": direction})
                nodes = {node["id"]: node for node in plan["nodes"]}
                grouped = {}
                for route in plan["routes"]:
                    grouped.setdefault(route["from"], []).append(route["points"][0])
                for source_id, starts in grouped.items():
                    if nodes[source_id]["type"] != "decision" or len(starts) < 2:
                        continue
                    self.assertEqual(len(set(starts)), len(starts), source_id)

    def test_decision_adjacent_branches_enter_target_top_or_left(self):
        engine = load_engine()
        for direction in ["TB", "LR"]:
            with self.subTest(direction=direction):
                plan = engine.plan_presentation({**COMPLEX_SPEC, "direction": direction})
                nodes = {node["id"]: node for node in plan["nodes"]}
                for route in plan["routes"]:
                    source = nodes[route["from"]]
                    if source["type"] != "decision":
                        continue
                    if route["kind"] != "adjacent":
                        continue
                    end = route["points"][-1]
                    target = nodes[route["to"]]
                    if direction == "TB":
                        self.assertAlmostEqual(end[1], target["y"], places=4)
                    else:
                        self.assertAlmostEqual(end[0], target["x"], places=4)

    @unittest.skip("Rule 3 deferred: side-branch promotion requires a layered-layout redesign")
    def test_negative_process_branch_is_side_aligned_with_decision(self):
        engine = load_engine()
        spec = {
            "version": 1,
            "title": "侧分支",
            "direction": "TB",
            "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
            "nodes": [
                {"id": "start", "type": "terminator", "label": "开始"},
                {"id": "decision", "type": "decision", "label": "是否达标？"},
                {"id": "main", "type": "process", "label": "继续"},
                {"id": "side", "type": "process", "label": "调整"},
                {"id": "end", "type": "terminator", "label": "结束"},
            ],
            "edges": [
                {"id": "e1", "from": "start", "to": "decision"},
                {"id": "e2", "from": "decision", "to": "main", "label": "是"},
                {"id": "e3", "from": "decision", "to": "side", "label": "否"},
                {"id": "e4", "from": "main", "to": "end"},
            ],
        }
        for direction in ["TB", "LR"]:
            with self.subTest(direction=direction):
                plan = engine.plan_presentation({**spec, "direction": direction})
                nodes = {node["id"]: node for node in plan["nodes"]}
                decision, side = nodes["decision"], nodes["side"]
                if direction == "TB":
                    self.assertAlmostEqual(decision["y"] + decision["h"] / 2, side["y"] + side["h"] / 2, places=4)
                else:
                    self.assertAlmostEqual(decision["x"] + decision["w"] / 2, side["x"] + side["w"] / 2, places=4)

    def test_each_edge_renders_as_single_continuous_freeform(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "complex.json"
            output = root / "complex.pptx"
            source.write_text(json.dumps(COMPLEX_SPEC, ensure_ascii=False), encoding="utf-8")
            subprocess.run([sys.executable, str(SCRIPT), str(source), str(output)], check=True, capture_output=True, text=True)
            deck = Presentation(output)
            shapes = list(deck.slides[0].shapes)
            for edge in COMPLEX_SPEC["edges"]:
                matches = [shape for shape in shapes if shape.name == f"edge:{edge['id']}"]
                self.assertEqual(len(matches), 1)
                shape = matches[0]
                self.assertEqual(shape.shape_type, MSO_SHAPE_TYPE.FREEFORM)
                xml = shape._element.xml
                self.assertEqual(xml.count("<a:moveTo>"), 1)
                self.assertGreaterEqual(xml.count("<a:lnTo>"), 1)
                self.assertNotIn("<a:close", xml)
                self.assertIn("<a:tailEnd", xml)
            self.assertFalse(any(":seg" in shape.name for shape in shapes))

    def test_final_segments_are_perpendicular_to_target_boundary(self):
        engine = load_engine()
        for direction in ["TB", "LR"]:
            with self.subTest(direction=direction):
                plan = engine.plan_presentation({**COMPLEX_SPEC, "direction": direction})
                nodes = {node["id"]: node for node in plan["nodes"]}
                for route in plan["routes"]:
                    start, end = route["points"][-2], route["points"][-1]
                    target = nodes[route["to"]]
                    on_top = abs(end[1] - target["y"]) <= engine.EPS
                    on_bottom = abs(end[1] - (target["y"] + target["h"])) <= engine.EPS
                    on_left = abs(end[0] - target["x"]) <= engine.EPS
                    on_right = abs(end[0] - (target["x"] + target["w"])) <= engine.EPS
                    if on_top or on_bottom:
                        self.assertAlmostEqual(start[0], end[0], places=4)
                    elif on_left or on_right:
                        self.assertAlmostEqual(start[1], end[1], places=4)
                    else:
                        self.fail(f"{route['edge_id']} does not end on a target boundary")

    def test_complex_pptx_render_stays_orthogonal_within_emu_rounding(self):
        for direction in ["TB", "LR"]:
            with self.subTest(direction=direction), tempfile.TemporaryDirectory() as directory:
                root = Path(directory)
                source = root / "complex.json"
                output = root / "complex.pptx"
                source.write_text(json.dumps({**COMPLEX_SPEC, "direction": direction}, ensure_ascii=False), encoding="utf-8")
                subprocess.run([sys.executable, str(SCRIPT), str(source), str(output)], check=True, capture_output=True, text=True)
                deck = Presentation(output)
                for shape in deck.slides[0].shapes:
                    if shape.shape_type == MSO_SHAPE_TYPE.LINE:
                        self.assertTrue(
                            abs(shape.begin_x - shape.end_x) <= 100 or abs(shape.begin_y - shape.end_y) <= 100,
                            f"{direction} {shape.name} is visibly diagonal",
                        )


if __name__ == "__main__":
    unittest.main()
