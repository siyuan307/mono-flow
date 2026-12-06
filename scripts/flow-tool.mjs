#!/usr/bin/env node
import { readFileSync, writeFileSync } from "node:fs";

const allowedTypes = new Set(["process", "decision", "terminator", "data", "document", "subprocess"]);

function issue(errors, code, message, path = "") {
  errors.push({ code, message, ...(path ? { path } : {}) });
}

function validateSpec(spec) {
  const errors = [];
  const warnings = [];
  if (!spec || typeof spec !== "object" || Array.isArray(spec)) {
    issue(errors, "INVALID_SPEC", "Root must be a JSON object");
    return { ok: false, errors, warnings, stats: { nodes: 0, edges: 0 } };
  }
  if (spec.version !== 1) issue(errors, "UNSUPPORTED_VERSION", "version must be 1", "version");
  if (typeof spec.title !== "string" || !spec.title.trim()) issue(errors, "MISSING_TITLE", "title is required", "title");
  if (!["TB", "LR"].includes(spec.direction)) issue(errors, "INVALID_DIRECTION", "direction must be TB or LR", "direction");
  if (spec.style?.palette !== "mono") issue(errors, "NON_MONO_PALETTE", "style.palette must be mono", "style.palette");

  const nodes = Array.isArray(spec.nodes) ? spec.nodes : [];
  const edges = Array.isArray(spec.edges) ? spec.edges : [];
  if (nodes.length === 0) issue(errors, "NO_NODES", "at least one node is required", "nodes");
  if (nodes.length > 100) issue(errors, "TOO_MANY_NODES", "a flow may contain at most 100 nodes", "nodes");

  const nodeIds = new Set();
  for (const [index, node] of nodes.entries()) {
    const path = `nodes[${index}]`;
    if (!node || typeof node !== "object") {
      issue(errors, "INVALID_NODE", "node must be an object", path);
      continue;
    }
    if (typeof node.id !== "string" || !node.id.trim()) {
      issue(errors, "MISSING_NODE_ID", "node.id is required", `${path}.id`);
    } else if (nodeIds.has(node.id)) {
      issue(errors, "DUPLICATE_NODE_ID", `duplicate node id: ${node.id}`, `${path}.id`);
    } else {
      nodeIds.add(node.id);
    }
    if (!allowedTypes.has(node.type)) issue(errors, "INVALID_NODE_TYPE", `unsupported node type: ${node.type}`, `${path}.type`);
    if (typeof node.label !== "string" || !node.label.trim()) issue(errors, "MISSING_NODE_LABEL", "node.label is required", `${path}.label`);
    else if (node.label.length > 80) issue(errors, "LABEL_TOO_LONG", "node.label must be 80 characters or fewer", `${path}.label`);
  }

  const edgeIds = new Set();
  const edgeKeys = new Set();
  const adjacency = new Map([...nodeIds].map((id) => [id, []]));
  const indegree = new Map([...nodeIds].map((id) => [id, 0]));
  for (const [index, edge] of edges.entries()) {
    const path = `edges[${index}]`;
    if (!edge || typeof edge !== "object") {
      issue(errors, "INVALID_EDGE", "edge must be an object", path);
      continue;
    }
    if (typeof edge.id !== "string" || !edge.id.trim()) issue(errors, "MISSING_EDGE_ID", "edge.id is required", `${path}.id`);
    else if (edgeIds.has(edge.id)) issue(errors, "DUPLICATE_EDGE_ID", `duplicate edge id: ${edge.id}`, `${path}.id`);
    else edgeIds.add(edge.id);
    if (!nodeIds.has(edge.from) || !nodeIds.has(edge.to)) {
      issue(errors, "DANGLING_EDGE", `edge references an unknown node: ${edge.from} -> ${edge.to}`, path);
      continue;
    }
    if (edge.from === edge.to) issue(errors, "SELF_LOOP", "self-loop edges are not allowed", path);
    if (typeof edge.label === "string" && edge.label.length > 30) issue(errors, "EDGE_LABEL_TOO_LONG", "edge.label must be 30 characters or fewer", `${path}.label`);
    const key = `${edge.from}\u0000${edge.to}`;
    if (edgeKeys.has(key)) issue(warnings, "DUPLICATE_EDGE", `duplicate edge: ${edge.from} -> ${edge.to}`, path);
    edgeKeys.add(key);
    adjacency.get(edge.from).push(edge.to);
    indegree.set(edge.to, indegree.get(edge.to) + 1);
  }

  const queue = [...nodeIds].filter((id) => indegree.get(id) === 0);
  const visited = new Set();
  while (queue.length) {
    const id = queue.shift();
    if (visited.has(id)) continue;
    visited.add(id);
    for (const next of adjacency.get(id) || []) {
      indegree.set(next, indegree.get(next) - 1);
      if (indegree.get(next) === 0) queue.push(next);
    }
  }
  if (visited.size < nodeIds.size) issue(warnings, "CYCLE_DETECTED", "flow contains a cycle; verify that feedback is intentional");
  for (const id of nodeIds) {
    if (!visited.has(id)) issue(warnings, "UNREACHABLE_NODE", `node is not reachable from a root: ${id}`, `nodes.${id}`);
  }

  return {
    ok: errors.length === 0,
    errors,
    warnings,
    stats: { nodes: nodes.length, edges: edges.length },
  };
}

function quote(value) {
  return String(value ?? "").replace(/\\/g, "\\\\").replace(/"/g, '\\"').replace(/\r?\n/g, " ");
}

function safeId(value, fallback, used) {
  let id = String(value ?? "").replace(/[^A-Za-z0-9_]/g, "_");
  if (!/^[A-Za-z_]/.test(id)) id = `n_${id}`;
  if (!id) id = fallback;
  let candidate = id;
  let suffix = 2;
  while (used.has(candidate)) candidate = `${id}_${suffix++}`;
  used.add(candidate);
  return candidate;
}

function idMap(nodes) {
  const used = new Set();
  return new Map(nodes.map((node, index) => [node.id, safeId(node.id, `node_${index}`, used)]));
}

function renderMermaid(spec) {
  const ids = idMap(spec.nodes);
  const lines = [
    '%%{init: {"theme":"neutral","themeVariables":{"fontFamily":"Microsoft YaHei","primaryColor":"#ffffff","primaryTextColor":"#000000","primaryBorderColor":"#000000","lineColor":"#000000","background":"#ffffff"}}}%%',
    `flowchart ${spec.direction}`,
  ];
  for (const node of spec.nodes) {
    const id = ids.get(node.id);
    const label = String(node.label).replace(/"/g, "&quot;").replace(/\r?\n/g, "<br/>");
    if (node.type === "decision") lines.push(`  ${id}{"${label}"}`);
    else if (node.type === "terminator") lines.push(`  ${id}(["${label}"])`);
    else if (node.type === "data") lines.push(`  ${id}[/"${label}"/]`);
    else if (node.type === "subprocess") lines.push(`  ${id}[["${label}"]]`);
    else lines.push(`  ${id}["${label}"]`);
  }
  for (const edge of spec.edges) {
    const from = ids.get(edge.from);
    const to = ids.get(edge.to);
    lines.push(edge.label ? `  ${from} -->|${String(edge.label).replace(/\|/g, "/")}| ${to}` : `  ${from} --> ${to}`);
  }
  return `${lines.join("\n")}\n`;
}

function renderD2(spec) {
  const ids = idMap(spec.nodes);
  const shapes = {
    process: "rectangle",
    decision: "diamond",
    terminator: "oval",
    data: "parallelogram",
    document: "page",
    subprocess: "rectangle",
  };
  const lines = [`direction: ${spec.direction === "TB" ? "top-to-bottom" : "left-to-right"}`];
  for (const node of spec.nodes) {
    lines.push(`${ids.get(node.id)}: ${JSON.stringify(node.label)} {`);
    lines.push(`  shape: ${shapes[node.type] || "rectangle"}`);
    lines.push('  style.fill: "#ffffff"');
    lines.push('  style.stroke: "#000000"');
    lines.push('  style.font-color: "#000000"');
    lines.push("}");
  }
  for (const edge of spec.edges) {
    lines.push(edge.label ? `${ids.get(edge.from)} -> ${ids.get(edge.to)}: ${JSON.stringify(edge.label)}` : `${ids.get(edge.from)} -> ${ids.get(edge.to)}`);
  }
  return `${lines.join("\n")}\n`;
}

function renderPlantUml(spec) {
  const ids = idMap(spec.nodes);
  const lines = ["@startuml", "skinparam monochrome true", "skinparam defaultFontName Microsoft YaHei", spec.direction === "TB" ? "top to bottom direction" : "left to right direction"];
  for (const node of spec.nodes) {
    const id = ids.get(node.id);
    const label = String(node.label).replace(/"/g, "'");
    if (node.type === "decision") lines.push(`diamond "${label}" as ${id}`);
    else if (node.type === "data") lines.push(`database "${label}" as ${id}`);
    else if (node.type === "subprocess") lines.push(`component "${label}" as ${id}`);
    else lines.push(`rectangle "${label}" as ${id}`);
  }
  for (const edge of spec.edges) {
    lines.push(edge.label ? `${ids.get(edge.from)} --> ${ids.get(edge.to)} : ${edge.label}` : `${ids.get(edge.from)} --> ${ids.get(edge.to)}`);
  }
  lines.push("@enduml");
  return `${lines.join("\n")}\n`;
}

function renderDot(spec) {
  const ids = idMap(spec.nodes);
  const shapes = {
    process: "box",
    decision: "diamond",
    terminator: "oval",
    data: "parallelogram",
    document: "note",
    subprocess: "box",
  };
  const lines = [
    "digraph flow {",
    `  rankdir=${spec.direction};`,
    '  graph [bgcolor="white", pad="0.25", nodesep="0.45", ranksep="0.55"];',
    '  node [fontname="Microsoft YaHei", fontsize=16, fontcolor="black", color="black", fillcolor="white", style="filled", penwidth=1.4];',
    '  edge [fontname="Microsoft YaHei", fontsize=12, fontcolor="black", color="black", penwidth=1.2, arrowsize=0.7];',
  ];
  for (const node of spec.nodes) {
    lines.push(`  ${ids.get(node.id)} [label=${JSON.stringify(node.label)}, shape=${shapes[node.type] || "box"}];`);
  }
  for (const edge of spec.edges) {
    lines.push(edge.label ? `  ${ids.get(edge.from)} -> ${ids.get(edge.to)} [label=${JSON.stringify(edge.label)}];` : `  ${ids.get(edge.from)} -> ${ids.get(edge.to)};`);
  }
  lines.push("}");
  return `${lines.join("\n")}\n`;
}

function parseArgs(argv) {
  const [command, input, ...rest] = argv;
  const options = {};
  for (let index = 0; index < rest.length; index += 1) {
    if (rest[index] === "--format") options.format = rest[++index];
    else if (rest[index] === "--output") options.output = rest[++index];
  }
  return { command, input, options };
}

function main() {
  const { command, input, options } = parseArgs(process.argv.slice(2));
  if (!command || !input) {
    console.error("Usage: flow-tool.mjs validate <flow.json> | render <flow.json> --format <mermaid|d2|plantuml|dot> [--output <file>]");
    process.exit(2);
  }
  let spec;
  try {
    spec = JSON.parse(readFileSync(input, "utf8"));
  } catch (error) {
    console.error(`Unable to read flow spec: ${error.message}`);
    process.exit(2);
  }
  const result = validateSpec(spec);
  if (command === "validate") {
    console.log(JSON.stringify(result, null, 2));
    if (!result.ok) process.exit(1);
    return;
  }
  if (command === "render") {
    if (!result.ok) {
      console.log(JSON.stringify(result, null, 2));
      process.exit(1);
    }
    const renderers = { mermaid: renderMermaid, d2: renderD2, plantuml: renderPlantUml, dot: renderDot };
    const renderer = renderers[options.format];
    if (!renderer) {
      console.error(`Unsupported format: ${options.format || "(missing)"}`);
      process.exit(2);
    }
    const output = renderer(spec);
    if (options.output) writeFileSync(options.output, output, "utf8");
    else process.stdout.write(output);
    return;
  }
  console.error(`Unknown command: ${command}`);
  process.exit(2);
}

main();
