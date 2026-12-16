import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

import * as plugin from "../plugins/ppt-expert/index.js";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(__dirname, "..");

test("1. Plugin LOC <= 250 and zero npm dependencies", () => {
  const indexPath = path.join(repoRoot, "plugins", "ppt-expert", "index.js");
  const pkgPath = path.join(repoRoot, "plugins", "ppt-expert", "package.json");

  const lines = fs.readFileSync(indexPath, "utf8").split(/\r?\n/);
  assert.ok(lines.length <= 250, `Expected index.js <= 250 lines, got ${lines.length}`);

  const pkg = JSON.parse(fs.readFileSync(pkgPath, "utf8"));
  const deps = pkg.dependencies ? Object.keys(pkg.dependencies) : [];
  assert.equal(deps.length, 0, `Expected zero dependencies, got: ${deps.join(", ")}`);
});

test("2. Plugin metadata & apply registers ppt_expert_exec with output.schema and output.render", () => {
  assert.equal(plugin.name, "ppt-expert");
  assert.ok(plugin.inject && typeof plugin.inject === "object");

  const registered = [];
  const mockCtx = {
    tools: {
      register(toolDef) {
        registered.push(toolDef);
      },
    },
  };
  plugin.apply(mockCtx, { workspaceRoot: repoRoot });

  assert.equal(registered.length, 1);
  const tool = registered[0];
  assert.equal(tool.name, "ppt_expert_exec");
  assert.equal(typeof tool.execute, "function");
  assert.ok(tool.output && typeof tool.output === "object");
  assert.ok(tool.output.schema && typeof tool.output.schema === "object");
  assert.equal(typeof tool.output.render, "function");

  const rendered = tool.output.render({}, { ok: true, ping: "pong" });
  assert.ok(Array.isArray(rendered) && rendered.length === 1);
  assert.equal(rendered[0].type, "text");
  assert.match(rendered[0].text, /"ping": "pong"/);
});

test("3. Unrelated CWD with rogue ppt_expert_engine.py still resolves engineRoot via PYTHONSAFEPATH=1", async () => {
  const origCwd = process.cwd();
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-expert-rogue-"));
  try {
    // Plant both a rogue module and a rogue package that explode if imported
    fs.writeFileSync(
      path.join(tmpDir, "ppt_expert_engine.py"),
      'print("POISON_MODULE")\nraise RuntimeError("ROGUE_CWD_IMPORTED")\n',
      "utf8"
    );
    const roguePkgDir = path.join(tmpDir, "ppt_expert_engine");
    fs.mkdirSync(roguePkgDir, { recursive: true });
    fs.writeFileSync(
      path.join(roguePkgDir, "__init__.py"),
      'print("POISON_PKG")\nraise RuntimeError("ROGUE_CWD_PKG_IMPORTED")\n',
      "utf8"
    );

    process.chdir(tmpDir);
    const registered = [];
    plugin.apply(
      { tools: { register: t => registered.push(t) } },
      { workspaceRoot: tmpDir }
    );
    const tool = registered[0];

    const res = await tool.execute({
      command: "list-assets",
      args: [],
      workspaceRoot: tmpDir,
    });

    assert.equal(res.ok, true, `Expected list-assets ok=true, got: ${JSON.stringify(res)}`);
    assert.ok(Array.isArray(res.presets) && res.presets.length > 0);
    assert.ok(Array.isArray(res.themes) && res.themes.length > 0);
    assert.ok(Array.isArray(res.templates) && res.templates.length > 0);
  } finally {
    process.chdir(origCwd);
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("4. Disallowed command returns INVALID_COMMAND", async () => {
  const registered = [];
  plugin.apply(
    { tools: { register: t => registered.push(t) } },
    { workspaceRoot: repoRoot }
  );
  const tool = registered[0];

  const res = await tool.execute({ command: "rm_all", args: [] });
  assert.equal(res.ok, false);
  assert.equal(res.error_code, "INVALID_COMMAND");
});

test("5. Broken pythonBin returns HOST_EXEC_FAILED", async () => {
  const registered = [];
  plugin.apply(
    { tools: { register: t => registered.push(t) } },
    { workspaceRoot: repoRoot, pythonBin: "/nonexistent/python3" }
  );
  const tool = registered[0];

  const res = await tool.execute({ command: "list-assets", args: [] });
  assert.equal(res.ok, false);
  assert.equal(res.error_code, "HOST_EXEC_FAILED");
});

test("6. Hardened plugin contract: ALLOWED_COMMANDS, engines.dsh, macOS Resources, --host-workspace rejection, and SKILL.md byte-parity", async () => {
  assert.ok(plugin.ALLOWED_COMMANDS.includes("get-asset"));
  assert.ok(plugin.ALLOWED_COMMANDS.includes("unpack-roundtrip"));

  const pkgPath = path.join(repoRoot, "plugins", "ppt-expert", "package.json");
  const pkg = JSON.parse(fs.readFileSync(pkgPath, "utf8"));
  assert.match(pkg.engines?.dsh ?? "", />=0\.3\.0-rc\.1/);

  // macOS Contents/Resources/ candidate in discoverPythonCandidates
  const tmpApp = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-expert-macos-"));
  try {
    const macosBin = path.join(tmpApp, "DSH.app", "Contents", "MacOS", "node");
    const resourcesPy = path.join(
      tmpApp,
      "DSH.app",
      "Contents",
      "Resources",
      "runtime",
      "primary-runtime",
      "dependencies",
      "python",
      "bin",
      "python3"
    );
    fs.mkdirSync(path.dirname(macosBin), { recursive: true });
    fs.mkdirSync(path.dirname(resourcesPy), { recursive: true });
    fs.writeFileSync(macosBin, "", "utf8");
    fs.writeFileSync(resourcesPy, "", "utf8");

    const candidates = plugin.discoverPythonCandidates({}, { DSH_NODE_EXECUTABLE: macosBin }, "darwin");
    assert.ok(
      candidates.includes(resourcesPy),
      `Expected macOS Resources python candidate ${resourcesPy} in ${JSON.stringify(candidates)}`
    );
  } finally {
    fs.rmSync(tmpApp, { recursive: true, force: true });
  }

  // --host-workspace rejection in args
  const registered = [];
  plugin.apply(
    { tools: { register: t => registered.push(t) } },
    { workspaceRoot: repoRoot }
  );
  const tool = registered[0];
  const hostWsRes = await tool.execute({
    command: "list-assets",
    args: ["--host-workspace", "/tmp"],
  });
  assert.equal(hostWsRes.ok, false);
  assert.equal(hostWsRes.error_code, "INVALID_ARGUMENTS");

  // Byte-parity between .dsh/skills/ppt-expert/SKILL.md and plugins/ppt-expert/skills/ppt-expert/SKILL.md
  const dshSkill = fs.readFileSync(path.join(repoRoot, ".dsh", "skills", "ppt-expert", "SKILL.md"));
  const pluginSkill = fs.readFileSync(path.join(repoRoot, "plugins", "ppt-expert", "skills", "ppt-expert", "SKILL.md"));
  assert.equal(Buffer.compare(dshSkill, pluginSkill), 0, "Expected byte-parity between .dsh and plugin SKILL.md");
});

test("7. Host workspace containment rejects caller workspaceRoot outside host root with INVALID_PATH", async () => {
  const registered = [];
  plugin.apply(
    { tools: { register: t => registered.push(t) } },
    { workspaceRoot: "/tmp/host" }
  );
  const tool = registered[0];

  const res = await tool.execute({
    command: "list-assets",
    args: [],
    workspaceRoot: "/tmp/other",
  });
  assert.equal(res.ok, false);
  assert.equal(res.error_code, "INVALID_PATH");
});
