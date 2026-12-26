import { execFile } from "node:child_process";
import { existsSync, readdirSync, realpathSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

const run = promisify(execFile);
const pkgRoot = realpathSync(fileURLToPath(new URL(".", import.meta.url)));

export function resolveEngineRoot(env = process.env) {
  if (env.PPT_EXPERT_ENGINE_ROOT && existsSync(path.join(env.PPT_EXPERT_ENGINE_ROOT, "ppt_expert_engine"))) {
    return path.resolve(env.PPT_EXPERT_ENGINE_ROOT);
  }
  return existsSync(path.join(pkgRoot, "ppt_expert_engine")) ? pkgRoot : path.resolve(pkgRoot, "../..");
}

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

export function buildRuntimeEnv(env = process.env, config = {}) {
  const engineRoot = resolveEngineRoot(env);
  const paths = [engineRoot];
  const localDeps = path.join(engineRoot, ".deps");
  if (existsSync(localDeps)) paths.push(localDeps);
  if (env.PYTHONPATH) paths.push(env.PYTHONPATH);
  const nextEnv = {
    ...env,
    PYTHONUTF8: "1",
    PYTHONIOENCODING: "utf-8",
    PYTHONSAFEPATH: "1",
    PYTHONPATH: paths.join(path.delimiter),
  };
  if (typeof config?.dataRoot === "string" && config.dataRoot.trim()) {
    nextEnv.PPT_EXPERT_DATA_ROOT = path.resolve(config.dataRoot.trim());
  }
  if (typeof config?.stagingRoot === "string" && config.stagingRoot.trim()) {
    nextEnv.PPT_EXPERT_STAGING_ROOT = path.resolve(config.stagingRoot.trim());
  }
  return nextEnv;
}

export function stderrTail(error, limit = 600) {
  const text = typeof error?.stderr === "string" ? error.stderr.trim() : "";
  if (!text) return "";
  return text.split(/\r?\n/).filter(line => line.trim()).slice(-6).join("\n").slice(-limit);
}

export function findEmbeddedPthFiles(pythonBin) {
  if (!pythonBin || typeof pythonBin !== "string") return [];
  const dirs = new Set();
  if (path.isAbsolute(pythonBin) || pythonBin.includes(path.sep) || pythonBin.includes("/")) {
    dirs.add(path.dirname(pythonBin));
    if (existsSync(pythonBin)) {
      try {
        dirs.add(path.dirname(realpathSync(pythonBin)));
      } catch {
        // Ignore realpath failure
      }
    }
  }
  const found = new Set();
  for (const dir of dirs) {
    if (!existsSync(dir)) continue;
    try {
      for (const entry of readdirSync(dir)) {
        if (/^python.*\._pth$/i.test(entry)) {
          const full = path.join(dir, entry);
          try {
            found.add(realpathSync(full));
          } catch {
            found.add(full);
          }
        }
      }
    } catch {
      // Ignore unreadable directory
    }
  }
  return [...found].sort();
}

export async function preflightPython(pythonBin, env = process.env, config = {}) {
  try {
    await run(pythonBin, ["-c", "import defusedxml, yaml, pptx, PIL, ppt_expert_engine"], {
      shell: false,
      windowsHide: true,
      timeout: 8000,
      env: buildRuntimeEnv(env, config),
    });
    return { ok: true, pythonBin };
  } catch (error) {
    const pthFiles = findEmbeddedPthFiles(pythonBin);
    const stderr = stderrTail(error);
    const isPth = pthFiles.length > 0;
    return {
      ok: false,
      pythonBin,
      error_code: isPth ? "PYTHON_EMBEDDED_PTH" : (error?.code ?? "PREFLIGHT_FAILED"),
      ...(pthFiles.length > 0 ? { pth_files: pthFiles } : {}),
      ...(stderr ? { stderr } : {}),
      ...(error?.message && !stderr ? { message: String(error.message).slice(0, 300) } : {}),
    };
  }
}

export async function resolveWorkingPython(config = {}, env = process.env, platform = process.platform) {
  if (config.pythonBin) {
    const diag = await preflightPython(config.pythonBin, env, config);
    if (diag.ok) {
      return { ok: true, pythonBin: config.pythonBin, diagnostics: [] };
    }
    return {
      ok: false,
      pythonBin: null,
      explicitPythonBin: config.pythonBin,
      diagnostics: [diag],
    };
  }

  const diagnostics = [];
  for (const cand of discoverPythonCandidates(config, env, platform)) {
    const diag = await preflightPython(cand, env, config);
    if (diag.ok) {
      return { ok: true, pythonBin: cand, diagnostics };
    }
    diagnostics.push(diag);
  }
  return { ok: false, pythonBin: null, diagnostics };
}

export function formatHostExecFailure(resolution) {
  const diagnostics = Array.isArray(resolution?.diagnostics) ? resolution.diagnostics : [];
  const hasPth = diagnostics.some(d => d.error_code === "PYTHON_EMBEDDED_PTH");
  const baseMessage = resolution?.explicitPythonBin
    ? `Configured pythonBin failed preflight without fallback: ${resolution.explicitPythonBin}`
    : "No Python runtime with defusedxml, PyYAML, python-pptx, Pillow, and ppt_expert_engine is available.";
  return {
    ok: false,
    error_code: "HOST_EXEC_FAILED",
    message: hasPth ? `${baseMessage} (PYTHON_EMBEDDED_PTH detected)` : baseMessage,
    ...(hasPth ? { diagnosis: "PYTHON_EMBEDDED_PTH" } : {}),
    candidates_tried: diagnostics,
  };
}
