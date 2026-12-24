import { execFile } from "node:child_process";
import { existsSync, realpathSync } from "node:fs";
import path from "node:path";
import { promisify } from "node:util";

import {
  buildRuntimeEnv,
  discoverPythonCandidates,
  formatHostExecFailure,
  resolveWorkingPython,
  stderrTail,
} from "./runtime.js";

const run = promisify(execFile);

export { buildRuntimeEnv, discoverPythonCandidates };

export const ALLOWED_COMMANDS = [
  "preflight",
  "list-assets",
  "get-asset",
  "validate-theme",
  "distill",
  "confirm-template",
  "reject-template",
  "freeze-contract",
  "init-run",
  "get-run-state",
  "save-fact-base",
  "confirm-fact-base",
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
  "recheck-deck",
];

export const name = "ppt-expert";
export const inject = { tools: { required: false } };

export async function runEngineCli({
  pythonBin,
  workspaceRoot,
  hostWorkspace,
  dataRoot,
  stagingRoot,
  command,
  args = [],
} = {}) {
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
  const runtimeConfig = {
    ...(pythonBin ? { pythonBin } : {}),
    ...(dataRoot ? { dataRoot } : {}),
    ...(stagingRoot ? { stagingRoot } : {}),
  };
  const resolution = await resolveWorkingPython(runtimeConfig);
  if (!resolution.ok) {
    return formatHostExecFailure(resolution);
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
    const res = await run(
      resolution.pythonBin,
      ["-m", "ppt_expert_engine.cli", "--host-workspace", authRoot, command, ...args],
      {
        shell: false,
        cwd,
        windowsHide: true,
        maxBuffer: 4 * 1024 * 1024,
        timeout: 180_000,
        env: buildRuntimeEnv(process.env, runtimeConfig),
      }
    );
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
    description: "Execute a deterministic Presentation Expert command (preflight, list-assets, get-asset, distill, confirm-template, save-fact-base, confirm-fact-base, plan, lint, build-pptx, qa-gate, unpack-roundtrip, patch).",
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
        dataRoot: config.dataRoot,
        stagingRoot: config.stagingRoot,
        command,
        args,
      }),
    output: {
      schema: { type: "object" },
      render: (_args, result) => [{ type: "text", text: JSON.stringify(result, null, 2) }],
    },
  });
}
