# Tasks: `ppt-expert-hardening-and-packaging`

## 1. Packaging & Security Foundations
- [x] 1.1 Add root `pyproject.toml`, `requirements.txt`, and `scripts/bootstrap_env.py` pinning `PyYAML`, `python-pptx`, `XlsxWriter`, `Pillow`, `lxml`, `defusedxml`.
- [x] 1.2 Upgrade `ppt_expert_engine/security.py`: enforce `allow_nan=False` in `atomic_write_json`, add strict `resolve_writable_workspace_path` / read-only asset boundary checks, and add full OPC `.rels` & duplicate ZIP member screening in `validate_pptx_archive()`.
- [x] 1.3 Update `ppt_expert_engine/cli.py`, `plugins/ppt-expert/package.json`, `plugins/ppt-expert/index.js`, and both `SKILL.md` files: separate inline JSON vs file paths, wrap CLI errors cleanly (no raw tracebacks), pass host-authorized `--host-workspace`, support `PPT_EXPERT_ENGINE_ROOT`, `engines.dsh` `>=0.3.0-rc.1`, macOS `Contents/Resources/`, `get-asset` / `unpack-roundtrip`, and verify `ppt_expert_engine` import in preflight.

## 2. Presets, Themes & Distillation Hardening
- [x] 2.1 Harden `ppt_expert_engine/preset_loader.py` and `ppt_expert_engine/theme_validator.py`: reject `NaN`/`Inf`, enforce `0 <= pct <= 100` on budget components, strict `bool` on `series_patterns_or_markers`, integer `max_rework_rounds`, and `0.04045` WCAG sRGB threshold.
- [x] 2.2 Harden `ppt_expert_engine/distill.py` and `ppt_expert_engine/contracts.py`: check source `.pptx` aspect ratio (reject non-16:9 with `UNSUPPORTED_ASPECT_RATIO`), deduplicate layouts by `(master, role, idx, quantized_bbox)`, persist bounding boxes and asset SHA-256 hashes, fix `anchor_a/b` text widths so both pass `lint_pre_svgs`, re-distill `templates/corp-default/`, and verify registry asset hashes in `list-assets` / `freeze-contract`.

## 3. Revision Lifecycle, Native Verification, QA & Transactional Patching
- [x] 3.1 Upgrade `ppt_expert_engine/workflow.py`: add reentrant per-run lock with Windows fallback, validate full `storyline_plan.json` schema, bind `confirmed_plan_sha256` & `contract_sha256` in `run_state.json` and `confirm-plan` idempotency payload, enforce `needs_human` guard, and enforce `build_manifest.json` (`svg_authored` vs `pptx_roundtrip`) + invalidation on `compile_slide` / `save_plan`.
- [x] 3.2 Upgrade `ppt_expert_engine/compiler.py`: detect `data-pptx-replace-with` via `defusedxml`, emit `theme_colors.py`-compatible slot keys and `pt -> px` typography, verify compiled OOXML chart/table parts exist (fail-closed `NATIVE_OBJECT_DEGRADED`), and route rebuilds through the active revision (`--roundtrip` when `pptx_roundtrip`).
- [x] 3.3 Upgrade `ppt_expert_engine/qa_lint.py` and `ppt_expert_engine/patcher.py`: validate `build_manifest.json` freshness in `run_qa_gate`, screen `.pptx` archives before post-lint, check `p:sp`/`p:pic`/`p:graphicFrame`, support `<tspan>`/`text-anchor`/innermost-bg WCAG in `lint_pre_svgs`, add `unpack_roundtrip`, and run `apply-review-patch` with `min(L1, profile)` rework cap, `meta.json` updates, and rollback.

## 4. Test Isolation, Regression Suite & Gate Certification
- [x] 4.1 Isolate `tests/test_presets_themes_distill.py` in `tempfile.TemporaryDirectory` (no mutation of repo `templates/` or `.staging`).
- [x] 4.2 Add regression tests in `tests/test_qa_patch_e2e.py` and `tests/test_plugin_contract.mjs` for all 7 P0s and key P1s.
- [x] 4.3 Upgrade `scripts/run_gate.py` and `scripts/archive_check.py` to map `AC-01..AC-15` to real test evidence, expand tree digest scope, and support `--require-committed` rejecting `UNCOMMITTED` head digests.
