# Renderer Selection

## Decision Tree

1. Need native editable PowerPoint shapes? Use `scripts/flow-to-pptx.py`.
2. Need broad Markdown/GitHub/docs integration? Use Mermaid.
3. Need clean automatic layout for architecture or method diagrams? Use D2.
4. Need formal academic/UML/activity diagrams? Use PlantUML.
5. Need deterministic graph layout and fine DOT control? Use Graphviz.
6. Need manual drag-and-drop editing? Use draw.io, then keep the canonical JSON as the semantic source.
7. Need hand-drawn whiteboard style? Use Excalidraw only when explicitly requested.

## Distilled Matrix

| Renderer | Best at | Limitation | Mono-flow use |
|---|---|---|---|
| Mermaid | Markdown-like source, docs integration, large ecosystem | Layout control is limited | Default docs adapter |
| D2 | Clean auto-layout, architecture and method diagrams | Requires D2 CLI for rendering | Preferred clean wireframe adapter |
| PlantUML | Formal UML, activity diagrams, papers | Syntax is more rigid | Academic formal adapter |
| Graphviz DOT | Deterministic graph layout, dense graphs | Manual styling can become verbose | Precision adapter |
| draw.io | Manual editing, broad shape library | Not text-first | Optional manual refinement |
| Excalidraw | Hand-drawn whiteboard collaboration | Style is intentionally informal | Not the default |
| mono-flow PPTX adapter | Native editable PowerPoint shapes and connectors | Requires `python-pptx` | Default for PPT deliverables |

## Principles Taken from High-Star Projects

- From Mermaid: text-first authoring, neutral theme, portable source.
- From D2: automatic layout, consistent geometry, global style tokens.
- From draw.io: editable artifacts, manual refinement, multiple export formats.
- From PlantUML: formal semantics, monochrome mode, academic readiness.
- From Graphviz: deterministic layout, explicit graph structure, reproducible output.
- From Excalidraw: fast sketching and collaboration, but only when the user wants that style.

## Output Policy

Always keep `flow.spec.json` as the canonical source. Renderers are replaceable adapters. `scripts/flow-to-image.py` provides a standalone SVG writer plus headless-browser PNG/PDF export that reuses the mono-flow layout engine and quality gate without PowerPoint. If a renderer is unavailable, generate its source and report that rendering was not performed.
