import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";

const script = fileURLToPath(new URL("../scripts/flow-tool.mjs", import.meta.url));
const validSpec = {
  version: 1,
  title: "测试流程",
  direction: "TB",
  style: { palette: "mono", fontFamily: "Microsoft YaHei", fontSize: 18 },
  nodes: [
    { id: "start", type: "terminator", label: "开始" },
    { id: "check", type: "decision", label: "是否合格？" },
    { id: "fix", type: "process", label: "修正" },
    { id: "end", type: "terminator", label: "结束" },
  ],
  edges: [
    { id: "e1", from: "start", to: "check" },
    { id: "e2", from: "check", to: "fix", label: "否" },
    { id: "e3", from: "check", to: "end", label: "是" },
  ],
};

function withSpec(spec, run) {
  const dir = mkdtempSync(join(tmpdir(), "mono-flow-test-"));
  const input = join(dir, "flow.json");
  writeFileSync(input, JSON.stringify(spec, null, 2), "utf8");
  try {
    return run(dir, input);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

function runCli(args) {
  return execFileSync(process.execPath, [script, ...args], { encoding: "utf8" });
}

test("validates a well-formed monochrome flow", () => {
  withSpec(validSpec, (_dir, input) => {
    const result = JSON.parse(runCli(["validate", input]));
    assert.equal(result.ok, true);
    assert.deepEqual(result.errors, []);
    assert.equal(result.stats.nodes, 4);
    assert.equal(result.stats.edges, 3);
  });
});

test("rejects dangling edges", () => {
  const spec = structuredClone(validSpec);
  spec.edges.push({ id: "bad", from: "start", to: "missing" });
  withSpec(spec, (_dir, input) => {
    assert.throws(() => runCli(["validate", input]), (error) => {
      const result = JSON.parse(error.stdout);
      assert.equal(result.ok, false);
      assert.ok(result.errors.some((item) => item.code === "DANGLING_EDGE"));
      return true;
    });
  });
});

test("rejects duplicate node ids", () => {
  const spec = structuredClone(validSpec);
  spec.nodes.push({ id: "start", type: "process", label: "重复" });
  withSpec(spec, (_dir, input) => {
    assert.throws(() => runCli(["validate", input]), (error) => {
      const result = JSON.parse(error.stdout);
      assert.ok(result.errors.some((item) => item.code === "DUPLICATE_NODE_ID"));
      return true;
    });
  });
});

test("rejects non-monochrome palettes", () => {
  const spec = structuredClone(validSpec);
  spec.style.palette = "colorful";
  withSpec(spec, (_dir, input) => {
    assert.throws(() => runCli(["validate", input]), (error) => {
      const result = JSON.parse(error.stdout);
      assert.ok(result.errors.some((item) => item.code === "NON_MONO_PALETTE"));
      return true;
    });
  });
});

test("renders Mermaid, D2, PlantUML and DOT sources", () => {
  withSpec(validSpec, (dir, input) => {
    for (const format of ["mermaid", "d2", "plantuml", "dot"]) {
      const output = join(dir, `flow.${format}`);
      runCli(["render", input, "--format", format, "--output", output]);
      const source = readFileSync(output, "utf8");
      assert.ok(source.includes("开始"));
      assert.ok(source.includes("是否合格？"));
      if (format === "mermaid") assert.match(source, /flowchart TB/);
      if (format === "d2") assert.match(source, /direction: top-to-bottom/);
      if (format === "plantuml") assert.match(source, /skinparam monochrome true/);
      if (format === "dot") assert.match(source, /rankdir=TB/);
    }
  });
});
