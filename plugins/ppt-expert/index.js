import { execFile } from "node:child_process";
import { existsSync, realpathSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

const run = promisify(execFile);
const pkgRoot = realpathSync(fileURLToPath(new URL(".", import.meta.url)));

function resolveEngineRoot(env = process.env) {
  if (env.PPT_EXPERT_ENGINE_ROOT && existsSync(path.join(env.PPT_EXPERT_ENGINE_ROOT, "ppt_expert_engine"))) {
    return path.resolve(env.PPT_EXPERT_ENGINE_ROOT);
  }
  return existsSync(path.join(pkgRoot, "ppt_expert_engine")) ? pkgRoot : path.resolve(pkgRoot, "../..");
}

export const ALLOWED_COMMANDS = [
  "list-assets",
  "get-asset",
  "validate-theme",
  "distill",
  "freeze-contract",
  "init-run",
  "get-run-state",
  "save-plan",
  "confirm-plan",
  "get-slide-brief",
  "compile-slide",
  "recall-viz",
  "preset-shape",
  "sync-icons",
  "measure-text",
  "qa-lint",
  "build-pptx",
  "qa-gate",
  "unpack-roundtrip",
  "apply-review-patch",
  "rollback-review-patch",
  "save-review-report",
  "render-preview",
  "delivery-gate",
];

export const name = "ppt-expert";
export const inject = { tools: { required: false } };

export function discoverPythonCandidates(config = {}, env = process.env, platform = process.platform) {
  const engineRoot = resolveEngineRoot(env);
  const candidates = [];
  if (config.pythonBin) candidates.push(config.pythonBin);
  if (env.PPT_EXPERT_PYTHON) candidates.push(env.PPT_EXPERT_PYTHON);
  const venvPy =
    platform === "win32"
      ? path.join(engineRoot, ".venv", "Scripts", "python.exe")
      : path.join(engineRoot, ".venv", "bin", "python3");
  if (existsSync(venvPy)) candidates.push(venvPy);

  const hostDir = path.dirname(env.DSH_NODE_EXECUTABLE || process.execPath);
  const dshCandidates =
    platform === "win32"
      ? [path.join(hostDir, "resources/runtime/primary-runtime/dependencies/python/python.exe")]
      : [
          path.resolve(hostDir, "../Resources/runtime/primary-runtime/dependencies/python/bin/python3"),
          path.join(hostDir, "resources/runtime/primary-runtime/dependencies/python/bin/python3"),
        ];
  for (const p of dshCandidates) {
    if (existsSync(p)) candidates.push(p);
  }
  candidates.push(platform === "win32" ? "python" : "python3");
  return candidates;
}

export function buildRuntimeEnv(env = process.env) {
  const engineRoot = resolveEngineRoot(env);
  const paths = [engineRoot];
  if (env.PYTHONPATH) paths.push(env.PYTHONPATH);
  return {
    ...env,
    PYTHONUTF8: "1",
    PYTHONIOENCODING: "utf-8",
    PYTHONSAFEPATH: "1",
    PYTHONPATH: paths.join(path.delimiter),
  };
}

function stderrTail(error, limit = 600) {
  const text = typeof error?.stderr === "string" ? error.stderr.trim() : "";
  if (!text) return "";
  return text.split(/\r?\n/).filter(line => line.trim()).slice(-6).join("\n").slice(-limit);
}

async function preflightPython(pythonBin, env = process.env) {
  try {
    await run(pythonBin, ["-c", "import defusedxml, yaml, pptx, PIL, ppt_expert_engine"], {
      shell: false,
      windowsHide: true,
      timeout: 8000,
      env: buildRuntimeEnv(env),
    });
    return true;
  } catch {
    return false;
  }
}

async function resolveWorkingPython(config = {}, env = process.env, platform = process.platform) {
  if (config.pythonBin) {
    return (await preflightPython(config.pythonBin, env)) ? config.pythonBin : null;
  }
  for (const cand of discoverPythonCandidates(config, env, platform)) {
    if (await preflightPython(cand, env)) return cand;
  }
  return null;
}

export async function runEngineCli({ pythonBin, workspaceRoot, hostWorkspace, command, args = [] } = {}) {
  if (!ALLOWED_COMMANDS.includes(command) || !Array.isArray(args) || args.some(a => typeof a !== "string")) {
    return {
      ok: false,
      error_code: "INVALID_COMMAND",
      message: `Disallowed or invalid command: ${String(command)}`,
    };
  }
  if (args.includes("--host-workspace")) {
    return {
      ok: false,
      error_code: "INVALID_ARGUMENTS",
      message: "Caller cannot override --host-workspace.",
    };
  }
  const py = await resolveWorkingPython(pythonBin ? { pythonBin } : {});
  if (!py) {
    return {
      ok: false,
      error_code: "HOST_EXEC_FAILED",
      message: "No Python runtime with defusedxml, PyYAML, python-pptx, Pillow, and ppt_expert_engine is available.",
    };
  }
  const rawAuth = path.resolve(hostWorkspace || workspaceRoot || process.cwd());
  const authRoot = existsSync(rawAuth) ? realpathSync(rawAuth) : rawAuth;
  const rawCwd = path.resolve(workspaceRoot || authRoot);
  const cwd = existsSync(rawCwd) ? realpathSync(rawCwd) : rawCwd;
  const rel = path.relative(authRoot, cwd);
  if (rel.startsWith("..") || path.isAbsolute(rel)) {
    return {
      ok: false,
      error_code: "INVALID_PATH",
      message: `Requested workspaceRoot escapes host-authorized root: ${cwd}`,
    };
  }
  try {
    const res = await run(py, ["-m", "ppt_expert_engine.cli", "--host-workspace", authRoot, command, ...args], {
      shell: false,
      cwd,
      windowsHide: true,
      maxBuffer: 4 * 1024 * 1024,
      timeout: 180_000,
      env: buildRuntimeEnv(),
    });
    return JSON.parse(res.stdout);
  } catch (error) {
    if (error?.stdout) {
      try {
        const parsed = JSON.parse(error.stdout);
        if (parsed && typeof parsed === "object") return parsed;
      } catch {
        // Fall through to bounded HOST_EXEC_FAILED
      }
    }
    return {
      ok: false,
      error_code: "HOST_EXEC_FAILED",
      message: "Cannot execute ppt_expert_engine.cli.",
      cause: error?.code ?? "EXEC_ERROR",
      ...(stderrTail(error) ? { detail: stderrTail(error) } : {}),
    };
  }
}

export function apply(ctx, config = {}) {
  if (typeof ctx?.tools?.register !== "function") return;
  const hostWs = path.resolve(config.workspaceRoot || process.cwd());
  ctx.tools.register({
    name: "ppt_expert_exec",
    description: "Execute a deterministic Presentation Expert command (list-assets, get-asset, distill, plan, lint, build-pptx, qa-gate, unpack-roundtrip, patch).",
    parameters: {
      type: "object",
      required: ["command"],
      properties: {
        command: { type: "string", enum: ALLOWED_COMMANDS },
        args: { type: "array", items: { type: "string" } },
        workspaceRoot: { type: "string" },
      },
    },
    execute: ({ command, args = [], workspaceRoot } = {}) =>
      runEngineCli({
        pythonBin: config.pythonBin,
        hostWorkspace: hostWs,
        workspaceRoot: workspaceRoot || hostWs,
        command,
        args,
      }),
    output: {
      schema: { type: "object" },
      render: (_args, result) => [{ type: "text", text: JSON.stringify(result, null, 2) }],
    },
  });
}
