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


PAYMENT_LAYOUT_SPEC = {
    "version": 1,
    "title": "付款底部布局",
    "direction": "TB",
    "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
    "layout": {
        "spine": {"ids": ["inspection", "return_doc", "payment_voucher", "end_success"]},
        "leftOf": [["finance_payment", "payment_voucher"]],
        "rightSideNodes": ["return_procurement"],
        "alignCenterY": [["payment_voucher", "finance_payment"], ["return_doc", "return_procurement"]],
    },
    "nodes": [
        {"id": "inspection", "type": "decision", "label": "验收是否合格？"},
        {"id": "return_doc", "type": "document", "label": "生成退货文档"},
        {"id": "finance_payment", "type": "process", "label": "财务付款"},
        {"id": "payment_voucher", "type": "document", "label": "生成付款凭证并归档"},
        {"id": "return_procurement", "type": "terminator", "label": "返回采购执行"},
        {"id": "end_success", "type": "terminator", "label": "结束"},
    ],
    "edges": [
        {"id": "e1", "from": "inspection", "to": "return_doc", "label": "不合格", "style": "dashed"},
        {"id": "e2", "from": "inspection", "to": "finance_payment", "label": "合格"},
        {"id": "e4", "from": "finance_payment", "to": "payment_voucher", "label": "成功"},
        {"id": "e5", "from": "return_doc", "to": "return_procurement", "label": "重新下单", "style": "dashed"},
        {"id": "e6", "from": "payment_voucher", "to": "end_success"},
    ],
}

RIGHT_RETURN_SPEC = {
    "version": 1,
    "title": "右侧共享退回主干",
    "direction": "TB",
    "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
    "layout": {"rightReturnBus": {"target": "return_bus", "edgeIds": ["e2", "e4"]}},
    "nodes": [
        {"id": "start", "type": "terminator", "label": "开始"},
        {"id": "d1", "type": "decision", "label": "主管是否通过？"},
        {"id": "d2", "type": "decision", "label": "终审是否通过？"},
        {"id": "end", "type": "terminator", "label": "进入采购执行"},
        {"id": "return_bus", "type": "terminator", "label": "退回处理"},
    ],
    "edges": [
        {"id": "e1", "from": "start", "to": "d1"},
        {"id": "e2", "from": "d1", "to": "return_bus", "label": "驳回", "style": "dashed"},
        {"id": "e3", "from": "d1", "to": "d2", "label": "通过"},
        {"id": "e4", "from": "d2", "to": "return_bus", "label": "驳回", "style": "dashed"},
        {"id": "e5", "from": "d2", "to": "end", "label": "通过"},
    ],
}

RIGHT_RETURN_MULTI_SPEC = {
    **RIGHT_RETURN_SPEC,
    "title": "右侧共享退回主干与多正向分支",
    "nodes": [
        *RIGHT_RETURN_SPEC["nodes"],
        {"id": "side", "type": "process", "label": "其他分支"},
    ],
    "edges": [
        *RIGHT_RETURN_SPEC["edges"],
        {"id": "e6", "from": "d1", "to": "side", "label": "其他"},
    ],
}

SIDE_ENTRY_SPEC = {
    "version": 1,
    "title": "单弯侧向进入",
    "direction": "TB",
    "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
    "nodes": [
        {"id": "start", "type": "terminator", "label": "开始"},
        {"id": "source", "type": "process", "label": "部门主管审批"},
        {"id": "dummy", "type": "process", "label": "并列节点"},
        {"id": "target", "type": "decision", "label": "主管是否通过？"},
    ],
    "edges": [
        {"id": "e1", "from": "start", "to": "source"},
        {"id": "e2", "from": "start", "to": "dummy"},
        {"id": "e3", "from": "source", "to": "target"},
    ],
}

DECISION_PORT_SPEC = {
    "version": 1,
    "title": "显式决策端口",
    "direction": "TB",
    "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
    "layout": {"decisionPorts": {"e2": "left", "e3": "bottom"}},
    "nodes": [
        {"id": "start", "type": "terminator", "label": "开始"},
        {"id": "decision", "type": "decision", "label": "是否合格？"},
        {"id": "left", "type": "process", "label": "返工"},
        {"id": "bottom", "type": "process", "label": "继续"},
    ],
    "edges": [
        {"id": "e1", "from": "start", "to": "decision"},
        {"id": "e2", "from": "decision", "to": "left", "label": "否"},
        {"id": "e3", "from": "decision", "to": "bottom", "label": "是"},
    ],
}

TARGET_PORT_SPEC = {
    "version": 1,
    "title": "显式目标端口",
    "direction": "TB",
    "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
    "layout": {
        "leftOf": [["target", "source"]],
        "alignCenterY": [["source", "target"]],
        "targetPorts": {"e1": "right"},
    },
    "nodes": [
        {"id": "source", "type": "process", "label": "来源"},
        {"id": "target", "type": "process", "label": "目标"},
    ],
    "edges": [
        {"id": "e1", "from": "source", "to": "target"},
    ],
}

RIGHT_RETURN_CONVERGING_SPEC = {
    "version": 1,
    "title": "右侧共享退回主干与左侧汇聚分支",
    "direction": "TB",
    "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
    "layout": {
        "rightReturnBus": {"target": "return_bus", "edgeIds": ["e2"]},
        "sharedBranches": [{"source": "d1", "edgeIds": ["e4", "e5"], "side": "left"}],
    },
    "nodes": [
        {"id": "start", "type": "terminator", "label": "开始"},
        {"id": "d1", "type": "decision", "label": "金额区间？"},
        {"id": "main", "type": "process", "label": "主分支"},
        {"id": "left1", "type": "subprocess", "label": "采购会签"},
        {"id": "left2", "type": "subprocess", "label": "法务会签"},
        {"id": "join", "type": "process", "label": "全部通过"},
        {"id": "return_bus", "type": "terminator", "label": "退回处理"},
    ],
    "edges": [
        {"id": "e1", "from": "start", "to": "d1"},
        {"id": "e2", "from": "d1", "to": "return_bus", "label": "驳回", "style": "dashed"},
        {"id": "e3", "from": "d1", "to": "main", "label": "主分支"},
        {"id": "e4", "from": "d1", "to": "left1", "label": "分支一"},
        {"id": "e5", "from": "d1", "to": "left2", "label": "分支二"},
        {"id": "e6", "from": "main", "to": "join"},
        {"id": "e7", "from": "left1", "to": "join"},
        {"id": "e8", "from": "left2", "to": "join"},
    ],
}


class LayoutEngineTests(unittest.TestCase):
    def test_spine_centers_nodes_and_equal_edge_gaps(self):
        engine = load_engine()
        spec = {
            "version": 1,
            "title": "中轴均匀分布",
            "direction": "TB",
            "style": {"palette": "mono", "fontFamily": "Microsoft YaHei", "fontSize": 18},
            "layout": {"spine": {"ids": ["a", "b", "c", "d"]}},
            "nodes": [
                {"id": "a", "type": "terminator", "label": "开始"},
                {"id": "b", "type": "decision", "label": "是否通过？"},
                {"id": "c", "type": "process", "label": "处理步骤"},
                {"id": "d", "type": "terminator", "label": "结束"},
                {"id": "side", "type": "process", "label": "旁支"},
            ],
            "edges": [
                {"id": "e1", "from": "a", "to": "b"},
                {"id": "e2", "from": "b", "to": "c", "label": "是"},
                {"id": "e3", "from": "b", "to": "side", "label": "否"},
                {"id": "e4", "from": "c", "to": "d"},
            ],
        }
        plan = engine.plan_presentation(spec)
        self.assertTrue(plan["quality"]["ok"], plan["quality"])
        nodes = {node["id"]: node for node in plan["nodes"]}
        centers = [nodes[node_id]["x"] + nodes[node_id]["w"] / 2 for node_id in ["a", "b", "c", "d"]]
        self.assertTrue(all(abs(center - centers[0]) < 1e-6 for center in centers))
        gaps = []
        for first, second in zip(["a", "b", "c"], ["b", "c", "d"]):
            first_bottom = nodes[first]["y"] + nodes[first]["h"]
            gaps.append(nodes[second]["y"] - first_bottom)
        self.assertTrue(all(abs(gap - gaps[0]) < 1e-6 for gap in gaps))
        self.assertGreater(gaps[0], 0)

    def test_decision_ports_force_distinct_source_vertices(self):
        engine = load_engine()
        plan = engine.plan_presentation(DECISION_PORT_SPEC)
        self.assertTrue(plan["quality"]["ok"], plan["quality"])
        nodes = {node["id"]: node for node in plan["nodes"]}
        routes = {route["edge_id"]: route for route in plan["routes"]}
        decision = nodes["decision"]
        left_start = routes["e2"]["points"][0]
        bottom_start = routes["e3"]["points"][0]
        self.assertAlmostEqual(left_start[0], decision["x"], places=4)
        self.assertAlmostEqual(left_start[1], decision["y"] + decision["h"] / 2, places=4)
        self.assertAlmostEqual(bottom_start[0], decision["x"] + decision["w"] / 2, places=4)
        self.assertAlmostEqual(bottom_start[1], decision["y"] + decision["h"], places=4)

    def test_routes_leave_bottom_edge_without_going_backward(self):
        engine = load_engine()
        plan = engine.plan_presentation(RIGHT_RETURN_SPEC)
        self.assertTrue(plan["quality"]["ok"], plan["quality"])
        nodes = {node["id"]: node for node in plan["nodes"]}
        routes = {route["edge_id"]: route for route in plan["routes"]}
        for edge_id in ["e1", "e3", "e5"]:
            route = routes[edge_id]
            source = nodes[route["from"]]
            if source["type"] == "decision":
                continue
            bottom = source["y"] + source["h"]
            self.assertAlmostEqual(route["points"][0][1], bottom, places=4)
            self.assertGreaterEqual(route["points"][1][1], route["points"][0][1])

    def test_target_port_forces_right_boundary_entry(self):
        engine = load_engine()
        plan = engine.plan_presentation(TARGET_PORT_SPEC)
        self.assertTrue(plan["quality"]["ok"], plan["quality"])
        nodes = {node["id"]: node for node in plan["nodes"]}
        route = next(route for route in plan["routes"] if route["edge_id"] == "e1")
        target = nodes["target"]
        self.assertEqual(len(route["points"]), 2)
        self.assertAlmostEqual(route["points"][-1][0], target["x"] + target["w"], places=4)
        self.assertAlmostEqual(route["points"][-2][1], route["points"][-1][1], places=4)

    def test_side_entry_uses_single_down_right_bend(self):
        engine = load_engine()
        plan = engine.plan_presentation(SIDE_ENTRY_SPEC)
        self.assertTrue(plan["quality"]["ok"], plan["quality"])
        nodes = {node["id"]: node for node in plan["nodes"]}
        route = next(route for route in plan["routes"] if route["edge_id"] == "e3")
        source = nodes["source"]
        target = nodes["target"]
        self.assertLess(source["x"] + source["w"] / 2, target["x"] + target["w"] / 2)
        self.assertEqual(len(route["points"]), 3)
        self.assertAlmostEqual(route["points"][0][0], route["points"][1][0], places=4)
        self.assertAlmostEqual(route["points"][1][1], route["points"][2][1], places=4)
        self.assertAlmostEqual(route["points"][2][0], target["x"], places=4)

    def test_payment_layout_aligns_documents_and_uses_horizontal_connectors(self):
        engine = load_engine()
        plan = engine.plan_presentation(PAYMENT_LAYOUT_SPEC)
        self.assertTrue(plan["quality"]["ok"], plan["quality"])
        nodes = {node["id"]: node for node in plan["nodes"]}
        routes = {route["edge_id"]: route for route in plan["routes"]}
        self.assertGreater(nodes["return_procurement"]["x"], max(node["x"] + node["w"] for node_id, node in nodes.items() if node_id != "return_procurement"))
        for node_id in ["return_doc", "payment_voucher", "end_success"]:
            self.assertAlmostEqual(nodes[node_id]["x"] + nodes[node_id]["w"] / 2, nodes["return_doc"]["x"] + nodes["return_doc"]["w"] / 2, places=4)
        self.assertAlmostEqual(nodes["return_doc"]["y"] + nodes["return_doc"]["h"] / 2, nodes["return_procurement"]["y"] + nodes["return_procurement"]["h"] / 2, places=4)
        self.assertAlmostEqual(nodes["finance_payment"]["y"] + nodes["finance_payment"]["h"] / 2, nodes["payment_voucher"]["y"] + nodes["payment_voucher"]["h"] / 2, places=4)
        self.assertLessEqual(nodes["return_doc"]["y"] + nodes["return_doc"]["h"], nodes["payment_voucher"]["y"])
        self.assertLessEqual(nodes["finance_payment"]["x"] + nodes["finance_payment"]["w"], nodes["payment_voucher"]["x"])
        self.assertEqual(len(routes["e5"]["points"]), 2)
        self.assertAlmostEqual(routes["e5"]["points"][0][1], routes["e5"]["points"][1][1], places=4)
        self.assertEqual(len(routes["e4"]["points"]), 2)
        self.assertAlmostEqual(routes["e4"]["points"][0][1], routes["e4"]["points"][1][1], places=4)
        self.assertAlmostEqual(routes["e6"]["points"][0][0], routes["e6"]["points"][-1][0], places=4)

    def test_right_return_bus_keeps_binary_decisions_straight(self):
        engine = load_engine()
        plan = engine.plan_presentation(RIGHT_RETURN_SPEC)
        self.assertTrue(plan["quality"]["ok"], plan["quality"])
        nodes = {node["id"]: node for node in plan["nodes"]}
        routes = {route["edge_id"]: route for route in plan["routes"]}
        bus = nodes["return_bus"]
        self.assertGreater(bus["x"], max(node["x"] + node["w"] for node_id, node in nodes.items() if node_id != "return_bus"))
        for edge_id, source_id, target_id in [("e3", "d1", "d2"), ("e5", "d2", "end")]:
            points = routes[edge_id]["points"]
            source = nodes[source_id]
            target = nodes[target_id]
            self.assertAlmostEqual(points[0][0], source["x"] + source["w"] / 2, places=4)
            self.assertAlmostEqual(points[0][1], source["y"] + source["h"], places=4)
            self.assertAlmostEqual(points[-1][0], target["x"] + target["w"] / 2, places=4)
            self.assertAlmostEqual(points[-1][1], target["y"], places=4)
        vertical_channels = []
        for edge_id in ["e2", "e4"]:
            points = routes[edge_id]["points"]
            source = nodes[routes[edge_id]["from"]]
            self.assertAlmostEqual(points[0][0], source["x"] + source["w"], places=4)
            vertical_channels.append({start[0] for start, end in zip(points, points[1:]) if abs(start[0] - end[0]) <= engine.EPS})
        self.assertTrue(vertical_channels[0] & vertical_channels[1])

    def test_right_return_bus_uses_recess_only_for_additional_forward_branch(self):
        engine = load_engine()
        plan = engine.plan_presentation(RIGHT_RETURN_MULTI_SPEC)
        self.assertTrue(plan["quality"]["ok"], plan["quality"])
        nodes = {node["id"]: node for node in plan["nodes"]}
        routes = {route["edge_id"]: route for route in plan["routes"]}
        main_points = routes["e3"]["points"]
        source = nodes["d1"]
        target = nodes["d2"]
        self.assertAlmostEqual(main_points[0][0], source["x"] + source["w"] / 2, places=4)
        self.assertAlmostEqual(main_points[-1][0], target["x"] + target["w"] / 2, places=4)
        recess_points = routes["e6"]["points"]
        side = nodes["side"]
        self.assertAlmostEqual(recess_points[0][0], source["x"], places=4)
        self.assertLess(recess_points[1][0], recess_points[0][0])
        self.assertAlmostEqual(recess_points[1][0], recess_points[2][0], places=4)
        self.assertAlmostEqual(recess_points[-1][0], side["x"] + side["w"] / 2, places=4)
        self.assertAlmostEqual(recess_points[-1][1], side["y"], places=4)
        self.assertAlmostEqual(recess_points[-2][0], recess_points[-1][0], places=4)

    def test_right_return_bus_stacks_side_branches_left_and_shares_join_trunk(self):
        engine = load_engine()
        plan = engine.plan_presentation(RIGHT_RETURN_CONVERGING_SPEC)
        self.assertTrue(plan["quality"]["ok"], plan["quality"])
        nodes = {node["id"]: node for node in plan["nodes"]}
        routes = {route["edge_id"]: route for route in plan["routes"]}
        main = nodes["main"]
        self.assertLess(nodes["left1"]["x"] + nodes["left1"]["w"], main["x"])
        self.assertLess(nodes["left2"]["x"] + nodes["left2"]["w"], main["x"])
        self.assertEqual(routes["e4"]["points"][0], routes["e5"]["points"][0])
        self.assertEqual(len(routes["e4"]["points"]), 3)
        self.assertEqual(len(routes["e5"]["points"]), 3)
        labels = {label["edge_id"]: label for label in plan["labels"]}
        for edge_id in ["e4", "e5"]:
            fork_x = routes[edge_id]["points"][1][0]
            label_x, label_y, label_w, label_h = labels[edge_id]["rect"]
            self.assertAlmostEqual(label_x + label_w / 2, fork_x, places=4)
        self.assertEqual(len(routes["e7"]["points"]), 3)
        self.assertEqual(len(routes["e8"]["points"]), 3)
        self.assertEqual(routes["e7"]["points"][-1], routes["e8"]["points"][-1])
        self.assertAlmostEqual(routes["e7"]["points"][-2][1], routes["e8"]["points"][-2][1], places=4)
        first_range = sorted((routes["e7"]["points"][-2][0], routes["e7"]["points"][-1][0]))
        second_range = sorted((routes["e8"]["points"][-2][0], routes["e8"]["points"][-1][0]))
        self.assertGreater(min(first_range[1], second_range[1]) - max(first_range[0], second_range[0]), 0)

    def test_right_return_bus_rejects_unknown_target(self):
        engine = load_engine()
        spec = {**RIGHT_RETURN_SPEC, "layout": {"rightReturnBus": {"target": "missing", "edgeIds": ["e2"]}}}
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "invalid.json"
            source.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
            with self.assertRaises(ValueError):
                engine.load_spec(source)

    def test_shared_branches_reject_unknown_source(self):
        engine = load_engine()
        spec = {**RIGHT_RETURN_CONVERGING_SPEC, "layout": {"sharedBranches": [{"source": "missing", "edgeIds": ["e4", "e5"]}]}}
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "invalid.json"
            source.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
            with self.assertRaises(ValueError):
                engine.load_spec(source)

    def test_layout_hints_reject_unknown_node(self):
        engine = load_engine()
        spec = {**PAYMENT_LAYOUT_SPEC, "layout": {**PAYMENT_LAYOUT_SPEC["layout"], "rightSideNodes": ["missing"]}}
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "invalid.json"
            source.write_text(json.dumps(spec, ensure_ascii=False), encoding="utf-8")
            with self.assertRaises(ValueError):
                engine.load_spec(source)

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
