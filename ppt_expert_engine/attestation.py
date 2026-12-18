"""Unified human attestation primitive for template and fact-base confirmation gates."""

from __future__ import annotations

import hashlib
import hmac
import json
import os
import secrets
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .errors import EngineError
from .security import atomic_write_json


def _utc_now() -> str:
    return datetime.now(timezone.utc).isoformat()


def generate_review_token() -> str:
    """Return deterministic test token if PPT_EXPERT_TEST_REVIEW_TOKEN is set, else 8-char hex."""
    override = os.environ.get("PPT_EXPERT_TEST_REVIEW_TOKEN", "").strip()
    if override:
        return override
    return secrets.token_hex(4)


def token_sha256(token: str) -> str:
    """Compute SHA-256 hex digest of a review token."""
    return hashlib.sha256(token.encode("utf-8")).hexdigest()


def record_attestation(
    dest_path: Path | str,
    subject_kind: str,
    subject_sha256: str,
    revision: str,
    review_token: str,
    expected_token_sha256: str,
    ack_codes: list[str] | None = None,
    required_warning_codes: list[str] | None = None,
    approver_channel: str = "human_cli",
    decision: str = "approved",
    alias: str | None = None,
) -> dict[str, Any]:
    """Validate review_token + warning acks and atomically write an attestation record."""
    if decision not in ("approved", "rejected"):
        raise EngineError(
            "INVALID_ATTESTATION_DECISION",
            f"Unsupported attestation decision: {decision!r}",
        )

    if (
        not isinstance(review_token, str)
        or not review_token.strip()
        or not expected_token_sha256
        or not hmac.compare_digest(token_sha256(review_token.strip()), expected_token_sha256)
    ):
        raise EngineError(
            "INVALID_REVIEW_TOKEN",
            f"Invalid review_token for {subject_kind} attestation.",
            {"subject_kind": subject_kind},
        )

    norm_acks = sorted({str(c).strip() for c in (ack_codes or []) if str(c).strip()})
    norm_required = sorted({str(c).strip() for c in (required_warning_codes or []) if str(c).strip()})

    if decision == "approved" and norm_required:
        ack_set = set(norm_acks)
        missing = [code for code in norm_required if code not in ack_set]
        if missing:
            raise EngineError(
                "UNACKED_WARNINGS",
                f"Unacknowledged warnings: {', '.join(missing)}. Pass --ack for each warning code.",
                {
                    "subject_kind": subject_kind,
                    "missing_ack_codes": missing,
                    "required_warning_codes": norm_required,
                    "ack_codes": norm_acks,
                },
            )

    doc: dict[str, Any] = {
        "schema_version": "1.0",
        "subject_kind": subject_kind,
        "subject_sha256": subject_sha256,
        "revision": revision,
        "approver_channel": str(approver_channel or "human_cli").strip() or "human_cli",
        "ack_codes": norm_acks,
        "decision": decision,
        "attested_at": _utc_now(),
    }
    if alias is not None:
        doc["alias"] = alias
    atomic_write_json(Path(dest_path), doc)
    return doc


def verify_attestation(
    attestation_path: Path | str,
    subject_kind: str,
    subject_sha256: str,
    revision: str | None = None,
    alias: str | None = None,
) -> tuple[bool, dict[str, Any] | None, str | None]:
    """Verify an attestation JSON file against expected subject_kind, sha256, and optional revision."""
    path = Path(attestation_path)
    if not path.is_file():
        return False, None, "missing_attestation"

    try:
        doc = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return False, None, "invalid_json"

    if not isinstance(doc, dict):
        return False, None, "invalid_attestation_type"

    if doc.get("subject_kind") != subject_kind:
        return False, doc, "subject_kind_mismatch"

    if doc.get("subject_sha256") != subject_sha256:
        return False, doc, "subject_sha256_mismatch"

    if revision is not None and doc.get("revision") != revision:
        return False, doc, "revision_mismatch"

    if alias is not None and doc.get("alias") is not None and doc.get("alias") != alias:
        return False, doc, "alias_mismatch"

    decision = doc.get("decision")
    if decision == "rejected":
        return False, doc, "rejected"
    if decision != "approved":
        return False, doc, "invalid_decision"

    return True, doc, None


def strip_review_tokens(payload: Any) -> Any:
    """Recursively remove 'review_token' keys from dicts/lists for CLI and plugin responses."""
    if isinstance(payload, dict):
        return {
            k: strip_review_tokens(v)
            for k, v in payload.items()
            if k != "review_token"
        }
    if isinstance(payload, list):
        return [strip_review_tokens(item) for item in payload]
    if isinstance(payload, tuple):
        return [strip_review_tokens(item) for item in payload]
    return payload
