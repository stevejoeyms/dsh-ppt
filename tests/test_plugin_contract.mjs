import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

import * as plugin from "../plugins/ppt-expert/index.js";
import * as runtime from "../plugins/ppt-expert/runtime.js";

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

test("8. ppt_expert_exec allows save-review-report and render-preview and rejects unknown commands", async () => {
  assert.ok(plugin.ALLOWED_COMMANDS.includes("save-review-report"));
  assert.ok(plugin.ALLOWED_COMMANDS.includes("render-preview"));

  const tmpWs = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-expert-v2-"));
  try {
    const registered = [];
    plugin.apply(
      { tools: { register: t => registered.push(t) } },
      { workspaceRoot: tmpWs }
    );
    const tool = registered[0];

    const initRes = await tool.execute({
      command: "init-run",
      args: ["--workspace", tmpWs, "--run-id", "plugin_v2_run"],
      workspaceRoot: tmpWs,
    });
    assert.equal(initRes.ok, true, `init-run failed: ${JSON.stringify(initRes)}`);

    const reportPayload = {
      is_isolated: true,
      findings: [
        {
          page_id: "p01",
          category: "layout",
          issue: "Header spacing slightly tight.",
          decision: "accept",
          reason: "Improves visual hierarchy.",
        },
      ],
    };
    const saveRepRes = await tool.execute({
      command: "save-review-report",
      args: [
        "--workspace",
        tmpWs,
        "--run-id",
        "plugin_v2_run",
        "--report-json",
        JSON.stringify(reportPayload),
      ],
      workspaceRoot: tmpWs,
    });
    assert.equal(saveRepRes.ok, true, `save-review-report failed: ${JSON.stringify(saveRepRes)}`);
    assert.equal(saveRepRes.is_isolated, true);
    assert.equal(saveRepRes.findings_count, 1);
    assert.equal(saveRepRes.accepted_count, 1);

    const samplePptx = path.join(tmpWs, "sample.pptx");
    fs.copyFileSync(path.join(repoRoot, "templates", "corp-default", "clean_template.pptx"), samplePptx);
    const previewRes = await tool.execute({
      command: "render-preview",
      args: ["--workspace", tmpWs, "--pptx", samplePptx],
      workspaceRoot: tmpWs,
    });
    assert.equal(previewRes.ok, true, `render-preview failed: ${JSON.stringify(previewRes)}`);
    assert.ok(
      previewRes.status === "SKIPPED_NO_RENDERER" || previewRes.status === "RENDERED",
      `Unexpected render-preview status: ${JSON.stringify(previewRes)}`
    );

    const unknownRes = await tool.execute({
      command: "unknown-v2-cmd",
      args: [],
      workspaceRoot: tmpWs,
    });
    assert.equal(unknownRes.ok, false);
    assert.equal(unknownRes.error_code, "INVALID_COMMAND");
  } finally {
    fs.rmSync(tmpWs, { recursive: true, force: true });
  }
});

test("9. V3 plugin contract: ALLOWED_COMMANDS, <=250 LOC, 3-way SKILL.md parity, and get-run-state fail-closed on corrupt .review JSON", async () => {
  assert.ok(plugin.ALLOWED_COMMANDS.includes("delivery-gate"));
  assert.ok(plugin.ALLOWED_COMMANDS.includes("rollback-review-patch"));
  assert.ok(plugin.ALLOWED_COMMANDS.includes("recheck-deck"));

  const indexPath = path.join(repoRoot, "plugins", "ppt-expert", "index.js");
  const lines = fs.readFileSync(indexPath, "utf8").split(/\r?\n/);
  assert.ok(lines.length <= 250, `Expected index.js <= 250 lines, got ${lines.length}`);

  const dshSkill = fs.readFileSync(path.join(repoRoot, ".dsh", "skills", "ppt-expert", "SKILL.md"));
  const pluginSkill = fs.readFileSync(path.join(repoRoot, "plugins", "ppt-expert", "skills", "ppt-expert", "SKILL.md"));
  const homeSkillPath = path.join(os.homedir(), ".dsh", "skills", "ppt-expert", "SKILL.md");
  assert.ok(fs.existsSync(homeSkillPath), `Expected user-level SKILL.md at ${homeSkillPath}`);
  const homeSkill = fs.readFileSync(homeSkillPath);
  assert.equal(Buffer.compare(dshSkill, pluginSkill), 0, "Expected byte-parity between .dsh and plugin SKILL.md");
  assert.equal(Buffer.compare(dshSkill, homeSkill), 0, "Expected byte-parity between .dsh and ~/.dsh SKILL.md");
  const skillText = dshSkill.toString("utf8");
  assert.ok(skillText.includes("recheck-deck"), "Expected read-only recheck guidance in SKILL.md");
  assert.ok(skillText.includes("ack-title-style"), "Expected title-style ack guidance in SKILL.md");
  assert.ok(skillText.includes("alignment"), "Expected alignment pre-stage guidance in SKILL.md");

  const tmpWs = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-expert-v3-"));
  try {
    const registered = [];
    plugin.apply(
      { tools: { register: t => registered.push(t) } },
      { workspaceRoot: tmpWs }
    );
    const tool = registered[0];

    const initRes = await tool.execute({
      command: "init-run",
      args: ["--workspace", tmpWs, "--run-id", "plugin_v3_run"],
      workspaceRoot: tmpWs,
    });
    assert.equal(initRes.ok, true, `init-run failed: ${JSON.stringify(initRes)}`);

    const gateRes = await tool.execute({
      command: "delivery-gate",
      args: ["--workspace", tmpWs, "--run-id", "plugin_v3_run"],
      workspaceRoot: tmpWs,
    });
    assert.equal(gateRes.ok, false);
    assert.equal(gateRes.delivery_decision, "UNVERIFIED");
    assert.equal(gateRes.evidence_milestone, "BUILD_READY");

    const rbRes = await tool.execute({
      command: "rollback-review-patch",
      args: ["--workspace", tmpWs, "--run-id", "plugin_v3_run"],
      workspaceRoot: tmpWs,
    });
    assert.equal(rbRes.ok, false);
    assert.equal(rbRes.error_code, "STALE_PATCH_SNAPSHOT");

    const reviewsDir = path.join(tmpWs, ".ppt-expert", "runs", "plugin_v3_run", ".review", "reviews");
    fs.mkdirSync(reviewsDir, { recursive: true });
    fs.writeFileSync(path.join(reviewsDir, "round_001.json"), "{corrupt_review_json", "utf8");

    const stateRes = await tool.execute({
      command: "get-run-state",
      args: ["--workspace", tmpWs, "--run-id", "plugin_v3_run"],
      workspaceRoot: tmpWs,
    });
    assert.equal(stateRes.ok, false);
    assert.equal(stateRes.error_code, "INVALID_REVIEW_REPORT");
    assert.ok(!JSON.stringify(stateRes).includes("Traceback"), "Expected no Python traceback in EngineError");

    const badPptm = path.join(tmpWs, "deck.pptm");
    fs.writeFileSync(badPptm, "not-a-pptx");
    const rcInvalid = await tool.execute({
      command: "recheck-deck",
      args: ["--workspace", tmpWs, "--run-id", "plugin_v3_run", "--pptx", badPptm],
      workspaceRoot: tmpWs,
    });
    assert.equal(rcInvalid.ok, false);
    assert.equal(rcInvalid.recheck_verdict, "INVALID_INPUT");
    const rechecksDir = path.join(tmpWs, ".ppt-expert", "runs", "plugin_v3_run", ".review", "rechecks");
    assert.ok(!fs.existsSync(rechecksDir), "INVALID_INPUT must not create recheck directory");

    const outsidePptx = path.join(os.tmpdir(), `outside_ppt_${Date.now()}.pptx`);
    fs.writeFileSync(outsidePptx, "x");
    try {
      const rcEscape = await tool.execute({
        command: "recheck-deck",
        args: ["--workspace", tmpWs, "--run-id", "plugin_v3_run", "--pptx", outsidePptx],
        workspaceRoot: tmpWs,
      });
      assert.equal(rcEscape.ok, false);
      assert.ok(
        rcEscape.recheck_verdict === "INVALID_INPUT" || rcEscape.error_code === "INVALID_PATH",
        `Expected INVALID_INPUT or INVALID_PATH, got ${JSON.stringify(rcEscape)}`
      );
    } finally {
      fs.rmSync(outsidePptx, { force: true });
    }
  } finally {
    fs.rmSync(tmpWs, { recursive: true, force: true });
  }
});

test("10. AC-31: V4 asset containment (get-asset) & passthrough wrappers (recall-viz, preset-shape, measure-text)", async () => {
  const tmpWs = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-expert-v4-"));
  try {
    const assetOk = await plugin.runEngineCli({
      workspaceRoot: tmpWs,
      command: "get-asset",
      args: ["--path", "third_party/ppt-master/skills/ppt-master/references/executor-chart.md"],
    });
    assert.equal(assetOk.ok, true, `get-asset failed: ${JSON.stringify(assetOk)}`);
    assert.ok(typeof assetOk.content === "string" && assetOk.content.length > 0);

    const assetDenied = await plugin.runEngineCli({
      workspaceRoot: tmpWs,
      command: "get-asset",
      args: ["--path", "third_party/ppt-master/skills/ppt-master/scripts/visualization_recall.py"],
    });
    assert.equal(assetDenied.ok, false);
    assert.equal(assetDenied.error_code, "INVALID_PATH");

    const recallRes = await plugin.runEngineCli({
      workspaceRoot: tmpWs,
      command: "recall-viz",
      args: ["--subcmd", "recall", "--page", "p01", "--tag", "revenue", "--tag", "trend", "--tag", "comparison"],
    });
    assert.equal(recallRes.ok, true, `recall-viz failed: ${JSON.stringify(recallRes)}`);

    const shapeRes = await plugin.runEngineCli({
      workspaceRoot: tmpWs,
      command: "preset-shape",
      args: ["--workspace", tmpWs, "--subcmd", "list"],
    });
    assert.equal(shapeRes.ok, true, `preset-shape list failed: ${JSON.stringify(shapeRes)}`);

    const measureRes = await plugin.runEngineCli({
      workspaceRoot: tmpWs,
      command: "measure-text",
      args: ["--workspace", tmpWs, "--subcmd", "measure", "--size", "16", "--json", "Revenue"],
    });
    assert.equal(measureRes.ok, true, `measure-text measure failed: ${JSON.stringify(measureRes)}`);

    const measureStFail = await plugin.runEngineCli({
      workspaceRoot: tmpWs,
      command: "measure-text",
      args: ["--workspace", tmpWs, "--subcmd", "measure", "--size", "16", "--st"],
    });
    assert.equal(measureStFail.ok, false);
    assert.equal(measureStFail.error_code, "INVALID_ARGUMENTS");

    const batchStdinFail = await plugin.runEngineCli({
      workspaceRoot: tmpWs,
      command: "preset-shape",
      args: ["--workspace", tmpWs, "render-batch", "--input", "-"],
    });
    assert.equal(batchStdinFail.ok, false);
    assert.equal(batchStdinFail.error_code, "INVALID_ARGUMENTS");

    const batchAbbrevStdinFail = await plugin.runEngineCli({
      workspaceRoot: tmpWs,
      command: "preset-shape",
      args: ["--workspace", tmpWs, "render-batch", "--in=-"],
    });
    assert.equal(batchAbbrevStdinFail.ok, false);
    assert.equal(batchAbbrevStdinFail.error_code, "INVALID_ARGUMENTS");

    const calibratePresetsFail = await plugin.runEngineCli({
      workspaceRoot: repoRoot,
      command: "measure-text",
      args: ["--workspace", repoRoot, "calibrate", "presets"],
    });
    assert.equal(calibratePresetsFail.ok, false);
    assert.equal(calibratePresetsFail.error_code, "INVALID_PATH");
  } finally {
    fs.rmSync(tmpWs, { recursive: true, force: true });
  }
});

test("11. AC-33: V5 runtime.js ._pth detection (PYTHON_EMBEDDED_PTH), explicit pythonBin no-fallback, and new ALLOWED_COMMANDS", async () => {
  for (const cmd of ["preflight", "confirm-template", "save-fact-base", "confirm-fact-base"]) {
    assert.ok(plugin.ALLOWED_COMMANDS.includes(cmd), `Expected ${cmd} in ALLOWED_COMMANDS`);
  }

  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-expert-pth-"));
  try {
    const fakePy = path.join(tmpDir, process.platform === "win32" ? "python.cmd" : "python3");
    if (process.platform === "win32") {
      fs.writeFileSync(fakePy, "@echo off\r\necho No module named defusedxml 1>&2\r\nexit /b 1\r\n", "utf8");
    } else {
      fs.writeFileSync(fakePy, "#!/bin/sh\necho 'No module named defusedxml' >&2\nexit 1\n", "utf8");
      fs.chmodSync(fakePy, 0o755);
    }
    const pthFile = path.join(tmpDir, "python312._pth");
    fs.writeFileSync(pthFile, "python312.zip\n.\n", "utf8");

    const resolution = await runtime.resolveWorkingPython({ pythonBin: fakePy });
    assert.equal(resolution.ok, false);
    assert.equal(resolution.explicitPythonBin, fakePy);
    assert.equal(resolution.diagnostics.length, 1);
    assert.equal(resolution.diagnostics[0].error_code, "PYTHON_EMBEDDED_PTH");
    assert.ok(Array.isArray(resolution.diagnostics[0].pth_files) && resolution.diagnostics[0].pth_files.length >= 1);

    const formatted = runtime.formatHostExecFailure(resolution);
    assert.equal(formatted.ok, false);
    assert.equal(formatted.error_code, "HOST_EXEC_FAILED");
    assert.equal(formatted.diagnosis, "PYTHON_EMBEDDED_PTH");
    assert.equal(formatted.candidates_tried.length, 1);

    const missingPy = path.join(tmpDir, "nonexistent-python");
    const noFallbackRes = await plugin.runEngineCli({
      pythonBin: missingPy,
      workspaceRoot: tmpDir,
      command: "preflight",
      args: [],
    });
    assert.equal(noFallbackRes.ok, false);
    assert.equal(noFallbackRes.error_code, "HOST_EXEC_FAILED");
    assert.equal(noFallbackRes.candidates_tried.length, 1);
    assert.equal(noFallbackRes.candidates_tried[0].pythonBin, missingPy);
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("12. AC-38: V5 no retokenize in ALLOWED_COMMANDS or SKILL.md", () => {
  assert.ok(!plugin.ALLOWED_COMMANDS.includes("retokenize"), "retokenize must not be in ALLOWED_COMMANDS");
  for (const rel of [
    path.join(".dsh", "skills", "ppt-expert", "SKILL.md"),
    path.join("plugins", "ppt-expert", "skills", "ppt-expert", "SKILL.md"),
  ]) {
    const content = fs.readFileSync(path.join(repoRoot, rel), "utf8");
    assert.ok(!/\bretokenize\b/i.test(content), `Found forbidden 'retokenize' in ${rel}`);
  }
});
