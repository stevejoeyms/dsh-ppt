import { execFile } from "node:child_process";
import { existsSync, realpathSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

const run = promisify(execFile);
const pkgRoot = realpathSync(fileURLToPath(new URL(".", import.meta.url)));
const engineRoot = existsSync(path.join(pkgRoot, "ppt_expert_engine"))
  ? pkgRoot
  : path.resolve(pkgRoot, "../..");

export const ALLOWED_COMMANDS = [
  "list-assets",
  "validate-theme",
  "distill",
  "freeze-contract",
  "init-run",
  "get-run-state",
  "save-plan",
  "confirm-plan",
  "compile-slide",
  "qa-lint",
  "build-pptx",
  "qa-gate",
  "apply-review-patch",
];

export const name = "ppt-expert";
export const inject = { tools: { required: false } };

export function discoverPythonCandidates(config = {}, env = process.env, platform = process.platform) {
  const candidates = [];
  if (config.pythonBin) candidates.push(config.pythonBin);
  if (env.PPT_EXPERT_PYTHON) candidates.push(env.PPT_EXPERT_PYTHON);
  const venvPy =
    platform === "win32"
      ? path.join(engineRoot, ".venv", "Scripts", "python.exe")
      : path.join(engineRoot, ".venv", "bin", "python3");
  if (existsSync(venvPy)) candidates.push(venvPy);

  const hostDir = path.dirname(env.DSH_NODE_EXECUTABLE || process.execPath);
  const dshPy =
    platform === "win32"
      ? path.join(hostDir, "resources/runtime/primary-runtime/dependencies/python/python.exe")
      : path.join(hostDir, "resources/runtime/primary-runtime/dependencies/python/bin/python3");
  if (existsSync(dshPy)) candidates.push(dshPy);
  candidates.push(platform === "win32" ? "python" : "python3");
  return candidates;
}

export function buildRuntimeEnv(env = process.env) {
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

async function resolveWorkingPython(config = {}, env = process.env, platform = process.platform) {
  if (config.pythonBin) {
    const ok = await preflightPython(config.pythonBin, env);
    if (!ok) return null;
    return config.pythonBin;
  }
  for (const cand of discoverPythonCandidates(config, env, platform)) {
    if (await preflightPython(cand, env)) return cand;
  }
  return null;
}

async function preflightPython(pythonBin, env = process.env) {
  try {
    await run(pythonBin, ["-c", "import defusedxml, yaml, pptx"], {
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

export async function runEngineCli({ pythonBin, workspaceRoot, command, args = [] } = {}) {
  if (!ALLOWED_COMMANDS.includes(command) || !Array.isArray(args) || args.some(a => typeof a !== "string")) {
    return {
      ok: false,
      error_code: "INVALID_COMMAND",
      message: `Disallowed or invalid command: ${String(command)}`,
    };
  }
  const py = await resolveWorkingPython(pythonBin ? { pythonBin } : {});
  if (!py) {
    return {
      ok: false,
      error_code: "HOST_EXEC_FAILED",
      message: "No Python runtime with defusedxml, PyYAML, and python-pptx is available.",
    };
  }
  const cwd = workspaceRoot || process.cwd();
  try {
    const res = await run(py, ["-m", "ppt_expert_engine.cli", command, ...args], {
      shell: false,
      cwd,
      windowsHide: true,
      maxBuffer: 4 * 1024 * 1024,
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
  const defaultWs = config.workspaceRoot || process.cwd();
  ctx.tools.register({
    name: "ppt_expert_exec",
    description: "Execute a deterministic Presentation Expert command (distill, plan, lint, build-pptx, qa-gate, patch).",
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
        workspaceRoot: workspaceRoot || defaultWs,
        command,
        args,
      }),
    output: {
      schema: { type: "object" },
      render: (_args, result) => [{ type: "text", text: JSON.stringify(result, null, 2) }],
    },
  });
}
