"""Unified CLI entrypoint for ppt_expert_engine."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Sequence

from .compiler import build_pptx
from .contracts import freeze_contract, list_assets
from .delivery import evaluate_delivery_gate
from .distill import distill_template
from .errors import EngineError
from .patcher import apply_review_patch, rollback_review_patch, unpack_roundtrip
from .qa_lint import lint_post_pptx, lint_pre_svgs, run_qa_gate
from .render_preview import render_pptx_preview
from .security import project_root, resolve_contained_path
from .theme_validator import load_and_validate_theme
from .workflow import (
    compile_slide,
    confirm_plan,
    get_run_details,
    init_run,
    load_run_state,
    run_dir_for,
    save_plan,
    save_review_report,
    slide_svg_sort_key,
    verify_contract_integrity,
)


def _read_json_arg(path_or_json: str, allowed_roots: list[Path]) -> Any:
    stripped = path_or_json.lstrip()
    if stripped.startswith(("{", "[")):
        try:
            return json.loads(path_or_json)
        except json.JSONDecodeError as exc:
            raise EngineError("INVALID_JSON", f"Malformed inline JSON argument: {exc}") from exc
    resolved = resolve_contained_path(path_or_json, allowed_roots)
    if not resolved.is_file():
        raise EngineError("INVALID_PATH", f"JSON file not found: {path_or_json}")
    try:
        return json.loads(resolved.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise EngineError("INVALID_JSON", f"Malformed JSON file '{resolved.name}': {exc}") from exc


def _resolve_workspace(raw_ws: str | None, host_ws: str | None) -> Path:
    if host_ws:
        host_resolved = Path(host_ws).resolve()
        if raw_ws and raw_ws != ".":
            cand = Path(raw_ws).resolve()
            if cand != host_resolved:
                try:
                    cand.relative_to(host_resolved)
                except ValueError as exc:
                    raise EngineError(
                        "INVALID_PATH",
                        f"Requested workspace '{raw_ws}' escapes host-authorized root '{host_resolved}'.",
                    ) from exc
            return cand
        return host_resolved
    return Path(raw_ws or ".").resolve()


def _parse_finding_ids(raw: list[str] | None) -> list[str] | None:
    if not raw:
        return None
    if len(raw) == 1 and raw[0].lstrip().startswith("["):
        try:
            parsed = json.loads(raw[0])
        except json.JSONDecodeError as exc:
            raise EngineError("INVALID_JSON", f"Malformed --finding-ids JSON: {exc}") from exc
        if not isinstance(parsed, list) or any(not isinstance(x, str) or not x.strip() for x in parsed):
            raise EngineError("INVALID_ARGUMENTS", "--finding-ids JSON must be a list of non-empty strings.")
        return [x.strip() for x in parsed]
    ids: list[str] = []
    for tok in raw:
        for part in tok.split(","):
            s = part.strip()
            if s:
                ids.append(s)
    return ids or None


class _JsonArgumentParser(argparse.ArgumentParser):
    def error(self, message: str) -> None:  # noqa: D401
        raise EngineError("INVALID_ARGUMENTS", message)


def build_parser() -> argparse.ArgumentParser:
    parser = _JsonArgumentParser(prog="ppt-expert", description="DSH PPT Expert Engine CLI")
    parser.add_argument("--host-workspace", default=None, help=argparse.SUPPRESS)
    sub = parser.add_subparsers(dest="command", required=True)

    sub.add_parser("list-assets", help="List presets, themes, and registered templates")

    ga = sub.add_parser("get-asset", help="Read an approved preset/theme/template asset inside engine_root")
    ga.add_argument("--path", required=True, help="Relative path under engine_root (e.g., presets/storyline_blueprints.md)")

    vt = sub.add_parser("validate-theme", help="Validate a theme JSON against WCAG/75-20-5/IBCS")
    vt.add_argument("theme", help="Theme ID or path to theme JSON")

    dt = sub.add_parser("distill", help="Distill a company .pptx template into templates/<alias>/")
    dt.add_argument("source_pptx", help="Path to source .pptx template")
    dt.add_argument("--alias", required=True, help="Explicit template alias")
    dt.add_argument("--force", action="store_true", help="Backup & replace existing alias")

    fc = sub.add_parser("freeze-contract", help="Freeze preset + template + theme into design_contract.json")
    fc.add_argument("--template", required=True, help="Registered template alias")
    fc.add_argument("--theme", default=None, help="Theme ID or JSON path")
    fc.add_argument("--preset", default="consulting-async", help="Preset profile ID")
    fc.add_argument("--override", default=None, help="Optional workspace preset_override.yaml")
    fc.add_argument("--output", default=None, help="Explicit output contract path")
    fc.add_argument("--workspace", default=".", help="Workspace root")

    ir = sub.add_parser("init-run", help="Initialize a new PPT generation run")
    ir.add_argument("--workspace", required=True)
    ir.add_argument("--run-id", required=True)
    ir.add_argument("--template", default="corp-default")
    ir.add_argument("--theme", default=None)
    ir.add_argument("--preset", default="consulting-async")
    ir.add_argument("--override", default=None)

    gs = sub.add_parser("get-run-state", help="Read run_state.json and artifact summaries for a run")
    gs.add_argument("--workspace", required=True)
    gs.add_argument("--run-id", required=True)

    sp = sub.add_parser("save-plan", help="Save storyline_plan.json")
    sp.add_argument("--workspace", required=True)
    sp.add_argument("--run-id", required=True)
    sp.add_argument("--plan", required=True, help="Path to plan JSON or inline JSON")
    sp.add_argument("--op-id", default=None)

    cp = sub.add_parser("confirm-plan", help="Confirm and lock storyline_plan.json")
    cp.add_argument("--workspace", required=True)
    cp.add_argument("--run-id", required=True)
    cp.add_argument("--op-id", default=None)

    cs = sub.add_parser("compile-slide", help="Stage a slide SVG into pages/<slide_id>/")
    cs.add_argument("--workspace", required=True)
    cs.add_argument("--run-id", required=True)
    cs.add_argument("--slide-id", required=True)
    cs.add_argument("--svg", required=True)

    ql = sub.add_parser("qa-lint", help="Run deterministic pre-compile or post-compile QA lint")
    ql.add_argument("--stage", required=True, choices=["pre", "post"])
    ql.add_argument("--workspace", required=True)
    ql.add_argument("--run-id", required=True)
    ql.add_argument("--target", default=None, help="Optional specific SVG or PPTX path")

    bp = sub.add_parser("build-pptx", help="Compile confirmed pages into native .pptx")
    bp.add_argument("--workspace", required=True)
    bp.add_argument("--run-id", required=True)
    bp.add_argument("--output", default=None)

    qg = sub.add_parser("qa-gate", help="Run full pre+post QA gate and emit qa_report.json")
    qg.add_argument("--workspace", required=True)
    qg.add_argument("--run-id", required=True)

    ur = sub.add_parser("unpack-roundtrip", help="Unpack a PPTX into .review/unpack/authoring-svg-flat/")
    ur.add_argument("--workspace", required=True)
    ur.add_argument("--run-id", required=True)
    ur.add_argument("--source-pptx", default=None)

    ap = sub.add_parser("apply-review-patch", help="Apply targeted slide patch (max 2 rework rounds)")
    ap.add_argument("--workspace", required=True)
    ap.add_argument("--run-id", required=True)
    ap.add_argument("--patches", required=True, help="Path to patches JSON list or inline JSON")
    ap.add_argument("--mode", default="svg_patch", choices=["svg_patch", "roundtrip_patch"])
    ap.add_argument("--source-pptx", default=None)
    ap.add_argument("--op-id", default=None)
    ap.add_argument("--finding-ids", nargs="+", default=None, help="Accepted finding IDs (comma-separated, space-separated, or JSON list)")
    ap.add_argument("--base-export-sha256", default=None)
    ap.add_argument("--origin", default="legacy", choices=["legacy", "finding_bound", "user_requested"])

    rb = sub.add_parser("rollback-review-patch", help="Roll forward a new revision restoring stack-top patch snapshot")
    rb.add_argument("--workspace", required=True)
    rb.add_argument("--run-id", required=True)
    rb.add_argument("--patch-id", default=None)

    sr = sub.add_parser("save-review-report", help="Persist blind review Adoption Table into review_report.json")
    sr.add_argument("--workspace", required=True)
    sr.add_argument("--run-id", required=True)
    sr.add_argument("--report-json", required=True, help="Path to review report JSON or inline JSON")
    sr.add_argument("--strict", action="store_true", help="Enforce V2 strict evidence, gate/pass checks, and round archiving")

    rp = sub.add_parser("render-preview", help="Post-PPTX PNG preview renderer (SKIPPED_NO_RENDERER unless --required)")
    rp.add_argument("--workspace", required=True)
    rp.add_argument("--pptx", default=None, help="Path to compiled .pptx inside workspace (optional if --run-id is given)")
    rp.add_argument("--output-dir", default=None)
    rp.add_argument("--run-id", default=None)
    rp.add_argument("--required", action="store_true")
    rp.add_argument("--contact-sheet", action="store_true")
    rp.add_argument("--backend", default="auto")

    dg = sub.add_parser("delivery-gate", help="Pure read-only delivery readiness evaluator")
    dg.add_argument("--workspace", required=True)
    dg.add_argument("--run-id", required=True)
    dg.add_argument("--require-cross-platform", action="store_true")

    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    try:
        args = parser.parse_args(argv)
        host_ws = getattr(args, "host_workspace", None)
        eng_root = project_root()

        if args.command == "list-assets":
            res = list_assets()
        elif args.command == "get-asset":
            allowed_asset_roots = [eng_root / "presets", eng_root / "themes", eng_root / "templates"]
            asset_path = resolve_contained_path(eng_root / args.path, allowed_asset_roots)
            if not asset_path.is_file():
                raise EngineError("INVALID_PATH", f"Asset not found: {args.path}")
            res = {"ok": True, "path": args.path, "content": asset_path.read_text(encoding="utf-8")}
        elif args.command == "validate-theme":
            ws_roots = [eng_root, Path(host_ws).resolve() if host_ws else Path.cwd().resolve()]
            res = {"ok": True, **load_and_validate_theme(args.theme, allowed_roots=ws_roots)}
        elif args.command == "distill":
            ws_roots = [eng_root, Path(host_ws).resolve() if host_ws else Path.cwd().resolve()]
            res = distill_template(args.source_pptx, alias=args.alias, force=args.force, allowed_roots=ws_roots)
        elif args.command == "freeze-contract":
            ws = _resolve_workspace(args.workspace, host_ws)
            res = freeze_contract(
                template_alias=args.template,
                theme_id=args.theme,
                preset_id=args.preset,
                override_path=args.override,
                output_path=args.output,
                workspace_root=ws,
            )
        elif args.command == "init-run":
            ws = _resolve_workspace(args.workspace, host_ws)
            res = init_run(
                workspace_root=ws,
                run_id=args.run_id,
                template_alias=args.template,
                theme_id=args.theme,
                preset_id=args.preset,
                override_path=args.override,
            )
        elif args.command == "get-run-state":
            ws = _resolve_workspace(args.workspace, host_ws)
            details = get_run_details(ws, args.run_id)
            res = {"ok": True, "state": details, **{k: v for k, v in details.items() if k != "ok"}}
        elif args.command == "save-plan":
            ws = _resolve_workspace(args.workspace, host_ws)
            plan_obj = _read_json_arg(args.plan, [ws, eng_root])
            res = save_plan(ws, args.run_id, plan_obj, caller_op_id=args.op_id)
        elif args.command == "confirm-plan":
            ws = _resolve_workspace(args.workspace, host_ws)
            res = confirm_plan(ws, args.run_id, caller_op_id=args.op_id)
        elif args.command == "compile-slide":
            ws = _resolve_workspace(args.workspace, host_ws)
            res = compile_slide(ws, args.run_id, args.slide_id, args.svg)
        elif args.command == "qa-lint":
            ws = _resolve_workspace(args.workspace, host_ws)
            rdir = run_dir_for(ws, args.run_id, create=False)
            allowed = [ws, eng_root]
            if args.stage == "pre":
                contract = verify_contract_integrity(rdir)
                state = load_run_state(rdir)
                is_rt = state.get("authoritative_mode") == "pptx_roundtrip"
                if args.target:
                    svgs = [resolve_contained_path(args.target, allowed)]
                elif is_rt:
                    rt_dir_raw = state.get("active_roundtrip_dir")
                    if not rt_dir_raw:
                        raise EngineError("PRE_GATE_FAILED", "Active roundtrip directory missing in run_state.json.")
                    rt_dir = resolve_contained_path(rt_dir_raw, [rdir])
                    svgs = sorted((rt_dir / "authoring-svg-flat").glob("slide_*.svg"), key=slide_svg_sort_key)
                else:
                    svgs = sorted((rdir / "pages").glob("*/slide.svg"), key=lambda p: slide_svg_sort_key(p.parent))
                res = lint_pre_svgs(svgs, contract, run_vendor_checker=not is_rt, require_6zones=not is_rt)
                if not res["ok"]:
                    raise EngineError("PRE_GATE_FAILED", "qa-lint --stage pre failed.", res)
            else:
                state = load_run_state(rdir)
                if args.target:
                    target_pptx = resolve_contained_path(args.target, allowed)
                else:
                    target_pptx = Path(state.get("export_pptx", rdir / "exports" / f"{args.run_id}.pptx"))
                res = lint_post_pptx(target_pptx)
                if not res["ok"]:
                    raise EngineError("POST_GATE_FAILED", "qa-lint --stage post failed.", res)
        elif args.command == "build-pptx":
            ws = _resolve_workspace(args.workspace, host_ws)
            res = build_pptx(ws, args.run_id, output_pptx=args.output)
        elif args.command == "qa-gate":
            ws = _resolve_workspace(args.workspace, host_ws)
            res = run_qa_gate(ws, args.run_id)
        elif args.command == "unpack-roundtrip":
            ws = _resolve_workspace(args.workspace, host_ws)
            res = unpack_roundtrip(ws, args.run_id, source_pptx=args.source_pptx)
        elif args.command == "apply-review-patch":
            ws = _resolve_workspace(args.workspace, host_ws)
            patches = _read_json_arg(args.patches, [ws, eng_root])
            res = apply_review_patch(
                ws,
                args.run_id,
                patches,
                caller_op_id=args.op_id,
                mode=args.mode,
                source_pptx=args.source_pptx,
                finding_ids=_parse_finding_ids(args.finding_ids),
                base_export_sha256=args.base_export_sha256,
                origin=args.origin,
            )
        elif args.command == "rollback-review-patch":
            ws = _resolve_workspace(args.workspace, host_ws)
            res = rollback_review_patch(ws, args.run_id, patch_id=args.patch_id)
        elif args.command == "save-review-report":
            ws = _resolve_workspace(args.workspace, host_ws)
            rep_obj = _read_json_arg(args.report_json, [ws, eng_root])
            res = save_review_report(ws, args.run_id, rep_obj, strict=args.strict)
        elif args.command == "render-preview":
            ws = _resolve_workspace(args.workspace, host_ws)
            res = render_pptx_preview(
                args.pptx,
                ws,
                output_dir=args.output_dir,
                run_id=args.run_id,
                required=args.required,
                contact_sheet=args.contact_sheet,
                backend=args.backend,
            )
        elif args.command == "delivery-gate":
            ws = _resolve_workspace(args.workspace, host_ws)
            res = evaluate_delivery_gate(
                ws,
                args.run_id,
                require_isolated=True,
                require_cross_platform=args.require_cross_platform,
            )
        else:
            raise EngineError("UNKNOWN_COMMAND", f"Unknown command: {args.command}")
        print(json.dumps(res, ensure_ascii=False, indent=2, allow_nan=False))
        return 0
    except EngineError as err:
        print(json.dumps(err.to_dict(), ensure_ascii=False, indent=2))
        return 2
    except Exception as exc:
        err = EngineError("INTERNAL_ERROR", f"Unexpected engine error: {exc}")
        print(json.dumps(err.to_dict(), ensure_ascii=False, indent=2))
        return 2


if __name__ == "__main__":
    sys.exit(main())
