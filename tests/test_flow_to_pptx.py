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
SPEC = {
    "version": 1,
    "title": "测试流程",
    "direction": "TB",
    "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
    "nodes": [
        {"id": "start", "type": "terminator", "label": "开始"},
        {"id": "check", "type": "decision", "label": "是否合格？"},
        {"id": "fix", "type": "process", "label": "修正"},
        {"id": "end", "type": "terminator", "label": "结束"},
    ],
    "edges": [
        {"id": "e1", "from": "start", "to": "check"},
        {"id": "e2", "from": "check", "to": "fix", "label": "否"},
        {"id": "e3", "from": "check", "to": "end", "label": "是"},
    ],
}
CONVERGING_SPEC = {
    "version": 1,
    "title": "汇聚流程",
    "direction": "TB",
    "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
    "nodes": [
        {"id": "left", "type": "process", "label": "左分支"},
        {"id": "right", "type": "process", "label": "右分支"},
        {"id": "target", "type": "process", "label": "跨模态特征融合"},
    ],
    "edges": [
        {"id": "e5", "from": "left", "to": "target"},
        {"id": "e6", "from": "right", "to": "target"},
    ],
}
CONVERGING_LR_SPEC = {**CONVERGING_SPEC, "direction": "LR"}
SKIP_SPEC = {
    "version": 1,
    "title": "跨层流程",
    "direction": "TB",
    "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
    "nodes": [
        {"id": "a", "type": "process", "label": "起点"},
        {"id": "b", "type": "process", "label": "中间步骤"},
        {"id": "c", "type": "process", "label": "目标"},
        {"id": "d", "type": "process", "label": "并列目标"},
    ],
    "edges": [
        {"id": "e1", "from": "a", "to": "b"},
        {"id": "e2", "from": "b", "to": "c"},
        {"id": "e4", "from": "b", "to": "d"},
        {"id": "e3", "from": "a", "to": "c"},
    ],
}


def load_engine():
    spec = importlib.util.spec_from_file_location("mono_flow_engine", SCRIPT)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class FlowToPptxTests(unittest.TestCase):
    def test_generates_editable_shapes_and_connectors(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "flow.json"
            output = root / "flow.pptx"
            source.write_text(json.dumps(SPEC, ensure_ascii=False), encoding="utf-8")
            subprocess.run(
                [sys.executable, str(SCRIPT), str(source), str(output)],
                check=True,
                capture_output=True,
                text=True,
            )
            self.assertTrue(output.exists())
            deck = Presentation(output)
            self.assertEqual(len(deck.slides), 1)
            auto_shapes = [
                shape for shape in deck.slides[0].shapes
                if shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
            ]
            routes = [
                shape for shape in deck.slides[0].shapes
                if shape.shape_type == MSO_SHAPE_TYPE.FREEFORM
            ]
            self.assertGreaterEqual(len(auto_shapes), len(SPEC["nodes"]))
            self.assertEqual(len(routes), len(SPEC["edges"]))
            shape_order = list(deck.slides[0].shapes)
            last_node_index = max(index for index, shape in enumerate(shape_order) if shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE)
            first_route_index = min(index for index, shape in enumerate(shape_order) if shape.shape_type == MSO_SHAPE_TYPE.FREEFORM)
            self.assertGreater(first_route_index, last_node_index)
            for shape in auto_shapes:
                self.assertGreaterEqual(shape.left, 0)
                self.assertGreaterEqual(shape.top, 0)
                self.assertLessEqual(shape.left + shape.width, deck.slide_width)
                self.assertLessEqual(shape.top + shape.height, deck.slide_height)
            self.assertTrue(any(shape.has_text_frame and shape.text == "测试流程" for shape in deck.slides[0].shapes))

    def test_keeps_deep_flow_inside_slide(self):
        spec_path = Path(__file__).resolve().parents[1] / "assets" / "flow.spec.json"
        spec = json.loads(spec_path.read_text(encoding="utf-8"))
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "deep.pptx"
            subprocess.run(
                [sys.executable, str(SCRIPT), str(spec_path), str(output)],
                check=True,
                capture_output=True,
                text=True,
            )
            deck = Presentation(output)
            auto_shapes = [
                shape for shape in deck.slides[0].shapes
                if shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
            ]
            self.assertEqual(len(auto_shapes), len(spec["nodes"]))
            for shape in auto_shapes:
                self.assertGreaterEqual(shape.left, 0)
                self.assertGreaterEqual(shape.top, 0)
                self.assertLessEqual(shape.left + shape.width, deck.slide_width)
                self.assertLessEqual(shape.top + shape.height, deck.slide_height)
            self.assertEqual(next(shape for shape in deck.slides[0].shapes if shape.name == "edge:e5").shape_type, MSO_SHAPE_TYPE.FREEFORM)
            engine = load_engine()
            plan = engine.plan_presentation(spec)
            route = next(route for route in plan["routes"] if route["edge_id"] == "e5")
            target = next(node for node in plan["nodes"] if node["id"] == "output")
            start, end = route["points"][-2], route["points"][-1]
            on_top = abs(end[1] - target["y"]) <= engine.EPS
            on_bottom = abs(end[1] - (target["y"] + target["h"])) <= engine.EPS
            on_left = abs(end[0] - target["x"]) <= engine.EPS
            on_right = abs(end[0] - (target["x"] + target["w"])) <= engine.EPS
            self.assertTrue(on_top or on_bottom or on_left or on_right)
            if on_top or on_bottom:
                self.assertAlmostEqual(start[0], end[0], places=4)
            else:
                self.assertAlmostEqual(start[1], end[1], places=4)

    def test_tb_converging_edges_enter_target_vertically(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "converging.json"
            output = root / "converging.pptx"
            source.write_text(json.dumps(CONVERGING_SPEC, ensure_ascii=False), encoding="utf-8")
            subprocess.run(
                [sys.executable, str(SCRIPT), str(source), str(output)],
                check=True,
                capture_output=True,
                text=True,
            )
            deck = Presentation(output)
            shapes = list(deck.slides[0].shapes)
            engine = load_engine()
            plan = engine.plan_presentation(CONVERGING_SPEC)
            self.assertEqual(plan["quality"]["non_perpendicular_entries"], [])
            for edge_id in ["e5", "e6"]:
                self.assertEqual(next(shape for shape in shapes if shape.name == f"edge:{edge_id}").shape_type, MSO_SHAPE_TYPE.FREEFORM)
                route = next(route for route in plan["routes"] if route["edge_id"] == edge_id)
                start, end = route["points"][-2], route["points"][-1]
                self.assertAlmostEqual(start[0], end[0], places=4)

    def test_lr_converging_edges_enter_target_horizontally(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "converging-lr.json"
            output = root / "converging-lr.pptx"
            source.write_text(json.dumps(CONVERGING_LR_SPEC, ensure_ascii=False), encoding="utf-8")
            subprocess.run(
                [sys.executable, str(SCRIPT), str(source), str(output)],
                check=True,
                capture_output=True,
                text=True,
            )
            deck = Presentation(output)
            shapes = list(deck.slides[0].shapes)
            engine = load_engine()
            plan = engine.plan_presentation(CONVERGING_LR_SPEC)
            self.assertEqual(plan["quality"]["non_perpendicular_entries"], [])
            for edge_id in ["e5", "e6"]:
                self.assertEqual(next(shape for shape in shapes if shape.name == f"edge:{edge_id}").shape_type, MSO_SHAPE_TYPE.FREEFORM)
                route = next(route for route in plan["routes"] if route["edge_id"] == edge_id)
                start, end = route["points"][-2], route["points"][-1]
                self.assertAlmostEqual(start[1], end[1], places=4)

    def test_skip_edges_use_only_orthogonal_segments(self):
        for direction in ["TB", "LR"]:
            with self.subTest(direction=direction), tempfile.TemporaryDirectory() as directory:
                root = Path(directory)
                source = root / "skip.json"
                output = root / "skip.pptx"
                spec = {**SKIP_SPEC, "direction": direction}
                source.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
                subprocess.run(
                    [sys.executable, str(SCRIPT), str(source), str(output)],
                    check=True,
                    capture_output=True,
                    text=True,
                )
                deck = Presentation(output)
                routes = [shape for shape in deck.slides[0].shapes if shape.shape_type == MSO_SHAPE_TYPE.FREEFORM]
                self.assertEqual(len(routes), len(spec["edges"]))
                engine = load_engine()
                plan = engine.plan_presentation(spec)
                self.assertEqual(plan["quality"]["diagonal_segments"], [])


if __name__ == "__main__":
    unittest.main()
