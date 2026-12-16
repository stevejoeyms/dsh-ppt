# Design: `ppt-expert-hardening-and-packaging`

## 1. Authoritative Revision & Transactional Mutation Architecture
- **Run Locking**: Acquire a per-run advisory file lock (`fcntl.flock` on `<run_dir>/.run.lock`) around mutating operations (`save-plan`, `confirm-plan`, `compile-slide`, `build-pptx`, `qa-gate`, `apply-review-patch`) so concurrent builds or patches serialize cleanly.
- **Plan & Contract Binding**:
  - `confirm-plan` validates full `storyline_plan.json` schema (non-empty `out_of_scope`, unique valid `slide_id`s, valid positive integer `seq`), stores `confirmed_plan_sha256` and `contract_sha256` in `run_state.json`, and hashes `confirmed_plan_sha256` into its idempotency request payload.
  - `require_confirmed_plan()` verifies `run_state.confirmed_plan_sha256 == sha256(storyline_plan.json)` and `plan.contract_sha256 == sha256(design_contract.json)`.
- **Build Manifest & Revision Routing**:
  - `build-pptx` writes `build_manifest.json` (`revision`, `authoritative_mode: "svg_authored" | "pptx_roundtrip"`, `contract_sha256`, `confirmed_plan_sha256`, `ordered_slides: [{slide_id, svg_sha256}]`, `export_path`, `export_sha256`, `expected_native_objects`).
  - `compile-slide` invalidates `build_manifest.json` (marks `stale: true`) and clears prior `qa_report.json` pass status.
  - `run_qa_gate` verifies `build_manifest.json` exists, `not stale`, matches current `contract_sha256`, `confirmed_plan_sha256`, ordered `slide_id -> svg_sha256` (from active revision's SVG directory), and `export_sha256` before transitioning to `ready`.
  - `apply-review-patch` executes inside an isolated `.review/roundtrip_<N>/` candidate directory, validates lint + post-lint + expected native objects, updates slide `meta.json` hashes on SVG patches, persists the active `pptx_roundtrip` revision in `run_state.json` & `build_manifest.json`, and commits `review_patch_request.json` + `rework_count` + `operation_id` atomically via a single revision manifest update. Subsequent `build-pptx` / `qa-gate` / `apply-review-patch` read from the active `pptx_roundtrip` workspace (`authoring-svg-flat/` + current export) rather than overwriting with stale `pages/*/slide.svg`.

## 2. Native Object Verification & OPC Security Screening
- **XML-Parsed Native Detection**: Parse slide SVGs with `defusedxml.ElementTree` to collect `expected_native_objects` (`chart`, `table`) per `slide_id` regardless of single/double XML quoting. Pass `--native-charts-and-tables` when `expected_native_objects` is non-empty, and verify the compiled `.pptx` contains corresponding `/ppt/charts/chart*.xml` relationships/parts or `<a:tbl>` frames; fail-closed with `NATIVE_OBJECT_DEGRADED` if any expected native object is missing.
- **OPC Relationship & ZIP Screening (`security.py`)**:
  - Before `vendor` or `python-pptx` opens any `.pptx`, `validate_pptx_archive()` checks: no duplicate ZIP member names, no path traversal, no external `TargetMode="External"` in any `.rels` XML part, and all internal `.rels` `Target`s resolve strictly inside the OPC package.
  - Reuse `validate_pptx_archive()` at both `distill` entry and standalone `qa-lint --target <pptx>` / `patcher` entry.
- **Strict Host-Engine Path Containment**:
  - `plugins/ppt-expert/index.js` passes `--workspace-root <authorized_root>` explicitly (or defaults to `cwd` only when called directly) and rejects caller arguments that try to override `--workspace-root` or write into engine read-only directories (`presets/`, `themes/`, `ppt_expert_engine/`, `third_party/`).
  - Engine `resolve_workspace_path()` / `resolve_output_path()` enforce containment for `--plan`, `--patches`, `--target`, `freeze-contract --output`, `run_dir_for()`, and all derived subpaths.

## 3. Source-Driven Distillation, Strict Validation & Packaging
- **Distillation**: Extract actual `prs.slide_width` / `prs.slide_height` from source `.pptx`; reject non-16:9 templates with `UNSUPPORTED_ASPECT_RATIO` (unless explicitly matching 16:9 tolerance) rather than fabricating 1920x1080; hash `(role, idx, quantized_bbox)` per master in layout deduplication and persist actual bounding boxes; verify template asset hashes during `freeze-contract` and `list-assets`.
- **Finite & Typed Validation**: Reject `NaN`/`Inf` in YAML/JSON (`allow_nan=False` in `atomic_write_json`), enforce `0 <= pct <= 100` on each theme budget component, require strict `bool` for `series_patterns_or_markers`, integer `max_rework_rounds`, and enforce `min(L1.max_rework_rounds, profile.max_rework_rounds)` + profile typography in `compiler.py`.
- **CLI Error Containment**: Separate `--plan-file` / `--patches-file` vs inline JSON cleanly (or parse JSON before checking filesystem path), and wrap top-level CLI parsing/execution in a structured JSON `EngineError` handler (no raw Python tracebacks).
- **Python Packaging & DSH Plugin**: Add root `pyproject.toml`, `requirements.txt`, and `scripts/bootstrap_env.py` (creates `.venv` and installs pinned dependencies). Support `PPT_EXPERT_ENGINE_ROOT` in `plugins/ppt-expert/index.js` for unpacked installations and verify `import ppt_expert_engine` alongside `defusedxml, yaml, pptx` in preflight.

## 4. Test Isolation & Gate Certification
- Refactor `tests/test_presets_themes_distill.py` to run exclusively inside `tempfile.TemporaryDirectory` without touching repo `templates/` or `templates/.staging`.
- Upgrade `scripts/run_gate.py` and `scripts/archive_check.py` so each `AC-01..AC-15` maps to explicit test case(s)/artifacts, the tree digest covers `ppt_expert_engine/`, `presets/`, `themes/`, `plugins/`, `tests/`, `scripts/`, `openspec/specs/`, `pyproject.toml`, `requirements.txt`, and `archive_check.py` rejects `UNCOMMITTED` head digests for release certification.
