# Verification: add-v6-governed-template-publication (M2)

## 1. Stage 1 Fast Gate & Test Execution (Codex Luna)
- `tests/test_v6_m2_governance.py` + `tests/test_v6_m2_e2e_binding.py` + `tests/test_v6_m2_part1.py` + `tests/test_v6_m2_part2.py`: **15 passed, 0 failed** (covers AC-46, AC-47, AC-48, AC-49, plus all P1 regression tests)
- `tests/test_v6_m1_distill.py` + `tests/test_presets_themes_distill.py` + `tests/test_v5_runtime_and_distill.py`: **31 passed, 0 failed**
- `tests/test_qa_patch_e2e.py`: **20 passed, 0 failed** (after `test_09` fix)
- `tests/test_plugin_contract.mjs`: **12 passed, 0 failed**
- `openspec validate --all --strict`: **5 passed, 0 failed**
- `third_party/ppt-master`: 0 modifications

## 2. Independent Audits & 1+1 Blind Review (Kimi 3.1 Pro M)
- **Left-Shift Audit (Template A)**: Flagged 4 blockers + 1 scope drift (I-12/I-18 theme derivation SSOT, AC-47 cross-client/unconfirmed matrix, AC-48/49 assertions, A/B/C zero-page consistency, `presets-and-themes` scope drift). All resolved prior to Apply.
- **Round 1 Blind Review (Template B)**: Found 4 P1s (P1-1 raw src & unreferenced media in `distill_shell`, P1-2 unverified candidate hash in `confirm_v6_template`, P1-3 `strict_bt709` dual-encoding bypass, P1-4 optional V6 DLC fields in `review --strict`). All 4 fixed by Hydrogen.
- **Round 2 Locked Verification (Template B)**: Confirmed P1-1, P1-2, P1-4 closed; flagged remaining adjacent-`series` `strict_bt709` gap in P1-3 (`theme_validator.py:349-353`). Fixed by Hydrogen and verified green via Codex Luna (15/15 M2, 31/31 regression).

## 3. Rollout Note
- Full Stage 2 `scripts/run_gate.py` + `archive_check.py` runs at V6 final seal after M3 (`add-v6-optional-distillation-assistance`).
