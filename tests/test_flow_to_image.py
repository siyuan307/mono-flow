import importlib.util
import json
import tempfile
import unittest
from pathlib import Path

SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "flow-to-image.py"

SPEC = {
    "version": 1,
    "title": "独立图像导出",
    "direction": "TB",
    "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
    "nodes": [
        {"id": "start", "type": "terminator", "label": "开始"},
        {"id": "check", "type": "decision", "label": "是否合格？"},
        {"id": "end", "type": "terminator", "label": "结束"},
    ],
    "edges": [
        {"id": "e1", "from": "start", "to": "check"},
        {"id": "e2", "from": "check", "to": "end", "label": "是"},
    ],
}


def load_exporter():
    spec = importlib.util.spec_from_file_location("mono_flow_image", SCRIPT)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class FlowToImageTests(unittest.TestCase):
    def test_svg_export_is_standalone_and_contains_shapes(self):
        exporter = load_exporter()
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "flow.json"
            output = root / "flow.svg"
            source.write_text(json.dumps(SPEC, ensure_ascii=False), encoding="utf-8")
            plan = exporter.build_plan(source)
            svg = exporter.render_svg(plan)
            output.write_text(svg, encoding="utf-8")
            self.assertTrue(output.exists())
            self.assertIn("<svg", svg)
            self.assertIn("独立图像导出", svg)
            self.assertIn("开始", svg)
            self.assertIn("结束", svg)
            self.assertIn("mono-arrow", svg)
            self.assertNotIn("pptx", svg.lower())
            self.assertTrue(plan["quality"]["ok"])

    def test_png_and_pdf_require_a_browser(self):
        exporter = load_exporter()
        try:
            exporter.find_browser()
        except SystemExit:
            self.skipTest("no headless browser available")
        self.assertTrue(Path(exporter.find_browser()).exists())


if __name__ == "__main__":
    unittest.main()
