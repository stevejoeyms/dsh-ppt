"""Unified CLI entrypoint for ppt_expert_engine."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Sequence

from .compiler import build_pptx
from .contracts import freeze_contract, list_assets
from .distill import distill_template
from .errors import EngineError
from .patcher import apply_review_patch
from .qa_lint import lint_post_pptx, lint_pre_svgs, run_qa_gate
from .theme_validator import load_and_validate_theme
from .workflow import (
    compile_slide,
    confirm_plan,
    init_run,
    load_run_state,
    run_dir_for,
    save_plan,
    verify_contract_integrity,
)


def _read_json_arg(path_or_json: str) -> dict | list:
    p = Path(path_or_json)
    if p.exists() and p.is_file():
        return json.loads(p.read_text(encoding="utf-8"))
    return json.loads(path_or_json)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="ppt-expert", description="DSH PPT Expert Engine CLI")
    sub = parser.add_subparsers(dest="command", required=True)

    sub.add_parser("list-assets", help="List presets, themes, and registered templates")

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

    gs = sub.add_parser("get-run-state", help="Read run_state.json for a run")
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

    ap = sub.add_parser("apply-review-patch", help="Apply targeted slide patch (max 2 rework rounds)")
    ap.add_argument("--workspace", required=True)
    ap.add_argument("--run-id", required=True)
    ap.add_argument("--patches", required=True, help="Path to patches JSON list or inline JSON")
    ap.add_argument("--mode", default="svg_patch", choices=["svg_patch", "roundtrip_patch"])
    ap.add_argument("--source-pptx", default=None)
    ap.add_argument("--op-id", default=None)

    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        if args.command == "list-assets":
            res = list_assets()
        elif args.command == "validate-theme":
            res = {"ok": True, **load_and_validate_theme(args.theme)}
        elif args.command == "distill":
            res = distill_template(args.source_pptx, alias=args.alias, force=args.force)
        elif args.command == "freeze-contract":
            res = freeze_contract(
                template_alias=args.template,
                theme_id=args.theme,
                preset_id=args.preset,
                override_path=args.override,
                output_path=args.output,
                workspace_root=args.workspace,
            )
        elif args.command == "init-run":
            res = init_run(
                workspace_root=args.workspace,
                run_id=args.run_id,
                template_alias=args.template,
                theme_id=args.theme,
                preset_id=args.preset,
                override_path=args.override,
            )
        elif args.command == "get-run-state":
            rdir = run_dir_for(args.workspace, args.run_id)
            res = {"ok": True, "state": load_run_state(rdir)}
        elif args.command == "save-plan":
            res = save_plan(args.workspace, args.run_id, _read_json_arg(args.plan), caller_op_id=args.op_id)
        elif args.command == "confirm-plan":
            res = confirm_plan(args.workspace, args.run_id, caller_op_id=args.op_id)
        elif args.command == "compile-slide":
            res = compile_slide(args.workspace, args.run_id, args.slide_id, args.svg)
        elif args.command == "qa-lint":
            rdir = run_dir_for(args.workspace, args.run_id)
            if args.stage == "pre":
                contract = verify_contract_integrity(rdir)
                if args.target:
                    svgs = [Path(args.target)]
                else:
                    svgs = sorted((rdir / "pages").glob("*/slide.svg"))
                res = lint_pre_svgs(svgs, contract)
                if not res["ok"]:
                    raise EngineError("PRE_GATE_FAILED", "qa-lint --stage pre failed.", res)
            else:
                state = load_run_state(rdir)
                target_pptx = Path(args.target) if args.target else Path(state.get("export_pptx", rdir / "exports" / f"{args.run_id}.pptx"))
                res = lint_post_pptx(target_pptx)
                if not res["ok"]:
                    raise EngineError("POST_GATE_FAILED", "qa-lint --stage post failed.", res)
        elif args.command == "build-pptx":
            res = build_pptx(args.workspace, args.run_id, output_pptx=args.output)
        elif args.command == "qa-gate":
            res = run_qa_gate(args.workspace, args.run_id)
        elif args.command == "apply-review-patch":
            patches = _read_json_arg(args.patches)
            res = apply_review_patch(
                args.workspace,
                args.run_id,
                patches,
                caller_op_id=args.op_id,
                mode=args.mode,
                source_pptx=args.source_pptx,
            )
        else:
            raise EngineError("UNKNOWN_COMMAND", f"Unknown command: {args.command}")
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0
    except EngineError as err:
        print(json.dumps(err.to_dict(), ensure_ascii=False, indent=2))
        return 2


if __name__ == "__main__":
    sys.exit(main())
