#!/usr/bin/env python3
"""Render a mono-flow spec to SVG, PNG or PDF without PowerPoint.

The layout, routing and quality gate come from flow-to-pptx.py. This script only
replaces the PPTX writer with a direct SVG writer, then uses a headless browser
for PNG/PDF rasterisation.
"""
import argparse
import importlib.util
import json
import shutil
import subprocess
import sys
import tempfile
from html import escape
from pathlib import Path

RENDERER = Path(__file__).with_name("flow-to-pptx.py")
DPI = 96.0
PT = DPI / 72.0
STROKE = 1.6
FONT = "Microsoft YaHei, Noto Sans CJK SC, Source Han Sans SC, sans-serif"


def load_engine():
    spec = importlib.util.spec_from_file_location("mono_flow_engine", RENDERER)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def build_plan(spec_path):
    engine = load_engine()
    spec = engine.load_spec(str(spec_path))
    plan = engine.plan_presentation(spec)
    if not plan["quality"]["ok"]:
        raise SystemExit("layout quality gate failed: " + json.dumps(plan["quality"], ensure_ascii=False))
    return plan


def find_browser():
    candidates = [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        "/usr/bin/google-chrome",
        "/usr/bin/chromium",
        "/usr/bin/chromium-browser",
    ]
    for candidate in candidates:
        if Path(candidate).exists():
            return candidate
    for name in ("chrome", "chromium", "chromium-browser", "msedge"):
        found = shutil.which(name)
        if found:
            return found
    raise SystemExit("no headless browser found for PNG/PDF export")


def px(value):
    return value * DPI


def node_shape(node):
    x, y, w, h = (px(node[key]) for key in ("x", "y", "w", "h"))
    kind = node["type"]
    common = 'fill="#ffffff" stroke="#000000" stroke-width="%.2f"' % STROKE
    if kind == "decision":
        cx, cy = x + w / 2, y + h / 2
        return f'<polygon points="{cx:.2f},{y:.2f} {x + w:.2f},{cy:.2f} {cx:.2f},{y + h:.2f} {x:.2f},{cy:.2f}" {common}/>'
    if kind == "terminator":
        return f'<rect x="{x:.2f}" y="{y:.2f}" width="{w:.2f}" height="{h:.2f}" rx="{h / 2:.2f}" ry="{h / 2:.2f}" {common}/>'
    if kind == "data":
        skew = min(w * 0.14, h * 0.5)
        return (
            f'<polygon points="{x + skew:.2f},{y:.2f} {x + w:.2f},{y:.2f} '
            f'{x + w - skew:.2f},{y + h:.2f} {x:.2f},{y + h:.2f}" {common}/>'
        )
    if kind == "document":
        base = y + h * 0.88
        return (
            f'<path d="M {x:.2f},{y:.2f} L {x + w:.2f},{y:.2f} L {x + w:.2f},{base:.2f} '
            f'Q {x + w * 0.75:.2f},{y + h * 1.06:.2f} {x + w * 0.5:.2f},{base:.2f} '
            f'T {x:.2f},{base:.2f} Z" {common}/>'
        )
    body = f'<rect x="{x:.2f}" y="{y:.2f}" width="{w:.2f}" height="{h:.2f}" {common}/>'
    if kind == "subprocess":
        inset = min(px(0.14), w * 0.1)
        body += (
            f'<line x1="{x + inset:.2f}" y1="{y:.2f}" x2="{x + inset:.2f}" y2="{y + h:.2f}" '
            f'stroke="#000000" stroke-width="{STROKE:.2f}"/>'
            f'<line x1="{x + w - inset:.2f}" y1="{y:.2f}" x2="{x + w - inset:.2f}" y2="{y + h:.2f}" '
            f'stroke="#000000" stroke-width="{STROKE:.2f}"/>'
        )
    return body


def node_text(node):
    x, y, w, h = (px(node[key]) for key in ("x", "y", "w", "h"))
    lines = node.get("lines") or [node["label"]]
    font = node["font_size"] * PT
    line_height = font * 1.25
    cx = x + w / 2
    start = y + h / 2 - line_height * (len(lines) - 1) / 2
    parts = []
    for index, line in enumerate(lines):
        parts.append(
            f'<text x="{cx:.2f}" y="{start + index * line_height:.2f}" font-family="{FONT}" '
            f'font-size="{font:.2f}" fill="#000000" text-anchor="middle" dominant-baseline="middle">'
            f"{escape(line)}</text>"
        )
    return "".join(parts)


def route_shape(route):
    points = " ".join(f"{px(x):.2f},{px(y):.2f}" for x, y in route["points"])
    dash = ' stroke-dasharray="7,5"' if route.get("dashed") else ""
    return (
        f'<polyline points="{points}" fill="none" stroke="#000000" stroke-width="{STROKE:.2f}"'
        f'{dash} marker-end="url(#mono-arrow)"/>'
    )


def label_shape(label):
    x, y, w, h = (px(value) for value in label["rect"])
    font = label["font_size"] * PT
    return (
        f'<text x="{x + w / 2:.2f}" y="{y + h / 2:.2f}" font-family="{FONT}" font-size="{font:.2f}" '
        f'fill="#000000" text-anchor="middle" dominant-baseline="middle">{escape(label["text"])}</text>'
    )


def render_svg(plan, scale=1.0):
    width = px(plan["slide_width"])
    height = px(plan["slide_height"])
    title_font = plan["title_font_size"] * PT
    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width * scale:.2f}" height="{height * scale:.2f}" '
        f'viewBox="0 0 {width:.2f} {height:.2f}">',
        "<defs>",
        '<marker id="mono-arrow" markerWidth="10" markerHeight="10" refX="9" refY="5" orient="auto" '
        'markerUnits="userSpaceOnUse"><path d="M0,0 L10,5 L0,10 z" fill="#000000"/></marker>',
        "</defs>",
        f'<rect x="0" y="0" width="{width:.2f}" height="{height:.2f}" fill="#ffffff"/>',
        f'<text x="{px(0.55):.2f}" y="{px(0.85):.2f}" font-family="{FONT}" font-size="{title_font:.2f}" '
        f'font-weight="700" fill="#000000">{escape(plan["title"])}</text>',
    ]
    parts.extend(node_shape(node) for node in plan["nodes"])
    parts.extend(node_text(node) for node in plan["nodes"])
    parts.extend(route_shape(route) for route in plan["routes"])
    parts.extend(label_shape(label) for label in plan["labels"])
    parts.append("</svg>")
    return "\n".join(parts)


def write_html(svg, plan, scale):
    width = plan["slide_width"] * scale
    height = plan["slide_height"] * scale
    return (
        "<!doctype html><html><head><meta charset=\"utf-8\"><style>"
        f"@page {{ size: {width:.3f}in {height:.3f}in; margin: 0; }}"
        "html,body{margin:0;padding:0;background:#ffffff}"
        "svg{display:block}"
        "</style></head><body>" + svg + "</body></html>"
    )


def rasterise(plan, svg, output, fmt, scale):
    browser = find_browser()
    with tempfile.TemporaryDirectory() as directory:
        root = Path(directory)
        html_path = root / "render.html"
        html_path.write_text(write_html(svg, plan, scale), encoding="utf-8")
        url = html_path.as_uri()
        if fmt == "png":
            width = round(plan["slide_width"] * DPI * scale)
            height = round(plan["slide_height"] * DPI * scale)
            args = [
                browser, "--headless=new", "--disable-gpu", "--hide-scrollbars",
                f"--window-size={width},{height}", "--force-device-scale-factor=1",
                f"--screenshot={output}", url,
            ]
        else:
            args = [
                browser, "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
                f"--print-to-pdf={output}", url,
            ]
        result = subprocess.run(args, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=300)
    if not Path(output).exists() or Path(output).stat().st_size == 0:
        raise SystemExit(
            f"{fmt} export failed: exit={result.returncode} "
            f"{result.stderr.decode('utf-8', errors='replace')[-500:]}"
        )


def main():
    parser = argparse.ArgumentParser(description="Export a mono-flow spec to SVG, PNG or PDF")
    parser.add_argument("spec")
    parser.add_argument("output")
    parser.add_argument("--format", choices=["svg", "png", "pdf"])
    parser.add_argument("--scale", type=float, default=1.0)
    args = parser.parse_args()

    output = Path(args.output)
    fmt = args.format or output.suffix.lstrip(".").lower()
    if fmt not in {"svg", "png", "pdf"}:
        raise SystemExit("output suffix must be .svg, .png or .pdf")

    plan = build_plan(Path(args.spec))
    svg = render_svg(plan, args.scale)
    output.parent.mkdir(parents=True, exist_ok=True)

    if fmt == "svg":
        output.write_text(svg, encoding="utf-8")
    else:
        rasterise(plan, svg, output, fmt, args.scale)

    print(json.dumps({
        "ok": True,
        "format": fmt,
        "output": str(output),
        "bytes": output.stat().st_size,
        "size_inches": [plan["slide_width"], plan["slide_height"]],
        "quality_ok": plan["quality"]["ok"],
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
