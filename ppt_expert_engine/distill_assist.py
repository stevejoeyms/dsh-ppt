"""V6 M3 optional bounded LLM assistance with strict sanitization, alias-isolated cache, and offline fallback."""

from __future__ import annotations

import base64
from dataclasses import dataclass, field
import hashlib
import io
import math
from pathlib import Path
import re
import threading
from typing import Any, Callable, Mapping, Sequence

from PIL import Image, ImageDraw, PngImagePlugin

from .distill_schemas import assert_finite_json, safe_json_dumps, safe_json_loads
from .errors import EngineError
from .runtime_paths import get_data_root, validate_client_alias
from .security import atomic_write_json, canonical_sha256

VALID_ASSIST_NODES = frozenset({"s2", "s3", "s5"})

_ABS_PATH_RE = re.compile(
    r"(?:[A-Za-z]:[/\\][^\s\"']+|/(?:Users|home|tmp|var|etc|opt|mnt|private|Volumes)/[^\s\"']*)"
)
_REVIEW_TOKEN_RE = re.compile(r"\brtok_[A-Za-z0-9_-]{6,}\b")
_FORBIDDEN_KEYS = frozenset(
    {
        "review_token",
        "review_token_sha256",
        "raw_text",
        "raw_business_text",
        "source_text",
        "business_text",
        "source_pptx",
        "file_path",
        "abs_path",
    }
)
_RHEOTRIC_OVERREACH_KEYS = frozenset(
    {
        "hard_taboos",
        "forbidden_uses",
        "geometry",
        "slot_constraints",
        "max_chars_per_slot",
        "max_bullets",
        "bbox",
        "bbox_emu",
    }
)


@dataclass(frozen=True)
class AssistConfig:
    """Bounded configuration for optional S2/S3/S5 LLM assistance."""

    enabled_nodes: tuple[str, ...] = ()
    timeout_s: float = 15.0
    max_calls_per_job: int = 20
    client_fn: Callable[[dict[str, Any]], Any] | None = None


@dataclass
class AssistTracker:
    """Tracks per-job LLM call count and node-level assist statuses."""

    llm_call_count: int = 0
    node_statuses: list[str] = field(default_factory=list)

    @property
    def assist_status(self) -> str:
        if not self.node_statuses:
            return "disabled"
        if "degraded" in self.node_statuses:
            return "degraded"
        if "active" in self.node_statuses:
            return "active"
        return "disabled"

    def record(self, status: str, calls_delta: int = 0) -> None:
        self.llm_call_count += max(0, int(calls_delta))
        self.node_statuses.append(status)

    def restore_from_checkpoint(self, doc: Mapping[str, Any] | None) -> None:
        """Restore prior stage llm_call_count and assist_status from a committed checkpoint."""
        if not isinstance(doc, Mapping):
            return
        cnt = doc.get("llm_call_count", 0)
        if isinstance(cnt, int) and not isinstance(cnt, bool) and cnt > 0:
            self.llm_call_count += cnt
        status = doc.get("assist_status")
        if status in ("active", "degraded", "disabled"):
            self.node_statuses.append(status)


def parse_assist_nodes(raw: str | Sequence[str] | None) -> tuple[str, ...]:
    """Parse --assist-nodes (e.g. 's2,s3,s5') into a normalized unique tuple."""
    if raw is None:
        return ()
    tokens: list[str] = []
    if isinstance(raw, str):
        parts = raw.split(",")
    else:
        parts = []
        for item in raw:
            parts.extend(str(item).split(","))
    for part in parts:
        node = part.strip().lower()
        if not node:
            continue
        if node not in VALID_ASSIST_NODES:
            raise EngineError(
                "INVALID_ARGUMENTS",
                f"Unsupported assist node {node!r}; allowed: {sorted(VALID_ASSIST_NODES)}.",
                {"node": node},
            )
        if node not in tokens:
            tokens.append(node)
    return tuple(tokens)


def _open_clean_image(png_bytes_or_path: bytes | Path | str) -> Image.Image:
    if isinstance(png_bytes_or_path, (str, Path)):
        raw_stream: io.BytesIO | Path = Path(png_bytes_or_path)
    elif isinstance(png_bytes_or_path, (bytes, bytearray)):
        raw_stream = io.BytesIO(bytes(png_bytes_or_path))
    else:
        raise EngineError("INVALID_ARGUMENTS", f"Expected PNG bytes or path, got {type(png_bytes_or_path).__name__}.")

    with Image.open(raw_stream) as img:
        img.load()
        if img.mode == "P":
            return img.convert("RGBA")
        if img.mode not in ("RGB", "RGBA", "L", "LA"):
            return img.convert("RGB")
        return img.copy()


def _encode_clean_png(img: Image.Image) -> bytes:
    clean = Image.frombytes(img.mode, img.size, img.tobytes())
    out = io.BytesIO()
    clean.save(out, format="PNG", pnginfo=PngImagePlugin.PngInfo(), optimize=False)
    return out.getvalue()


def strip_image_metadata(png_bytes_or_path: bytes | Path | str) -> bytes:
    """Re-encode PNG cleanly via Pillow, stripping tEXt/zTXt/iTXt/EXIF metadata chunks."""
    work = _open_clean_image(png_bytes_or_path)
    return _encode_clean_png(work)


def _neutral_mask_fill(mode: str) -> Any:
    if mode == "RGBA":
        return (216, 220, 226, 255)
    if mode == "L":
        return 216
    if mode == "LA":
        return (216, 255)
    return (216, 220, 226)


_FALLBACK_BODY_BAND_BBOX = (0.0, 150.0, 1920.0, 820.0)


def extract_page_text_bboxes(page: Mapping[str, Any] | None) -> list[list[float]]:
    """Extract 1920x1080 normalized [x, y, w, h] bboxes for text/table regions on a page_index page."""
    if not isinstance(page, Mapping):
        return []
    bboxes: list[list[float]] = []
    fallback_added = False
    for obj in page.get("objects", []):
        if not isinstance(obj, Mapping):
            continue
        cat = str(obj.get("category", "")).lower()
        has_text = int(obj.get("text_char_count", 0) or 0) > 0
        if cat in ("text", "table") or has_text:
            bbox = obj.get("bbox")
            if isinstance(bbox, (list, tuple)) and len(bbox) == 4:
                bx, by, bw, bh = float(bbox[0]), float(bbox[1]), float(bbox[2]), float(bbox[3])
                if bw > 0 and bh > 0:
                    bboxes.append([bx, by, bw, bh])
                    continue
            if not fallback_added:
                bboxes.append(list(_FALLBACK_BODY_BAND_BBOX))
                fallback_added = True
    return bboxes


def redact_image_regions(
    png_bytes_or_path: bytes | Path | str,
    text_bboxes: Sequence[Sequence[float | int]] | None = None,
    redact_header_footer: bool = True,
) -> bytes:
    """Mask text/header/footer regions with solid neutral blocks and strip all PNG/EXIF metadata."""
    work = _open_clean_image(png_bytes_or_path)
    img_w, img_h = work.size
    draw = ImageDraw.Draw(work)
    fill = _neutral_mask_fill(work.mode)

    if redact_header_footer and img_w > 0 and img_h > 0:
        header_y1 = max(1, int(math.ceil(img_h * 0.10)))
        footer_y0 = min(img_h - 1, int(math.floor(img_h * 0.92)))
        draw.rectangle((0, 0, img_w, header_y1), fill=fill)
        draw.rectangle((0, footer_y0, img_w, img_h), fill=fill)

    if text_bboxes and img_w > 0 and img_h > 0:
        scale_x = img_w / 1920.0
        scale_y = img_h / 1080.0
        for bbox in text_bboxes:
            if not isinstance(bbox, (list, tuple)) or len(bbox) != 4:
                continue
            bx, by, bw, bh = float(bbox[0]), float(bbox[1]), float(bbox[2]), float(bbox[3])
            if bw <= 0 or bh <= 0:
                bx, by, bw, bh = _FALLBACK_BODY_BAND_BBOX
            x0 = max(0, int(math.floor(bx * scale_x)))
            y0 = max(0, int(math.floor(by * scale_y)))
            x1 = min(img_w, int(math.ceil((bx + bw) * scale_x)))
            y1 = min(img_h, int(math.ceil((by + bh) * scale_y)))
            if x1 > x0 and y1 > y0:
                draw.rectangle((x0, y0, x1, y1), fill=fill)

    return _encode_clean_png(work)


def _sanitize_string(val: str, forbidden_tokens: Sequence[str]) -> str:
    out = _REVIEW_TOKEN_RE.sub("[REDACTED_TOKEN]", val)
    out = _ABS_PATH_RE.sub("[REDACTED_PATH]", out)
    for tok in forbidden_tokens:
        if tok and tok in out:
            out = out.replace(tok, "[REDACTED]")
    return out


def sanitize_outbound_payload(payload: Any, forbidden_tokens: Sequence[str] | None = None) -> Any:
    """Recursively strip/redact absolute paths, review_token, and raw business text."""
    toks = [str(t) for t in (forbidden_tokens or ()) if isinstance(t, str) and t.strip()]

    def _walk(node: Any) -> Any:
        if isinstance(node, str):
            return _sanitize_string(node, toks)
        if isinstance(node, Path):
            return "[REDACTED_PATH]"
        if isinstance(node, (bytes, bytearray)):
            return None
        if isinstance(node, dict):
            cleaned: dict[str, Any] = {}
            for k, v in node.items():
                key_str = str(k)
                if key_str.lower() in _FORBIDDEN_KEYS:
                    continue
                cleaned[_sanitize_string(key_str, toks)] = _walk(v)
            return cleaned
        if isinstance(node, (list, tuple)):
            return [_walk(item) for item in node]
        return node

    sanitized = _walk(payload)
    assert_finite_json(sanitized)
    return sanitized


def _alias_cache_dir(alias: str) -> Path:
    validate_client_alias(alias)
    return (get_data_root() / "clients" / alias / "assist_cache").resolve()


def _cache_path(alias: str, node: str, payload: dict[str, Any]) -> Path:
    digest = hashlib.sha256(canonical_sha256(payload).encode("utf-8")).hexdigest()[:32]
    return _alias_cache_dir(alias) / f"{node}_{digest}.json"


def _read_cache(cache_file: Path) -> dict[str, Any] | None:
    if not cache_file.is_file():
        return None
    try:
        data = safe_json_loads(cache_file.read_text(encoding="utf-8"), error_code="INVALID_JSON")
        if isinstance(data, dict):
            return data
    except Exception:
        return None
    return None


def _write_cache(cache_file: Path, data: dict[str, Any]) -> None:
    cache_file.parent.mkdir(parents=True, exist_ok=True)
    atomic_write_json(cache_file, data)


def _invoke_client(
    config: AssistConfig,
    request_payload: dict[str, Any],
) -> tuple[dict[str, Any] | None, bool]:
    """Invoke config.client_fn with timeout protection. Returns (parsed_dict_or_None, attempted)."""
    if config.client_fn is None:
        return None, False

    done = threading.Event()
    result_box: dict[str, Any] = {}

    def _call() -> None:
        try:
            result_box["value"] = config.client_fn(request_payload)  # type: ignore[misc]
        except Exception as exc:
            result_box["error"] = exc
        finally:
            done.set()

    worker = threading.Thread(target=_call, daemon=True, name="distill-assist-client")
    worker.start()
    if not done.wait(timeout=max(0.01, float(config.timeout_s))):
        return None, True
    if "error" in result_box:
        return None, True
    raw = result_box.get("value")

    if isinstance(raw, str):
        try:
            raw = safe_json_loads(raw, error_code="INVALID_JSON")
        except Exception:
            return None, True
    if not isinstance(raw, dict):
        return None, True
    try:
        assert_finite_json(raw)
    except Exception:
        return None, True
    return raw, True


def _encode_redacted_images(
    images: Mapping[str, bytes | Path | str] | Sequence[bytes | Path | str] | None,
    *,
    text_bboxes: Sequence[Sequence[float | int]] | None = None,
    text_bboxes_by_id: Mapping[str, Sequence[Sequence[float | int]]] | None = None,
    redact_header_footer: bool = True,
) -> list[dict[str, str]]:
    encoded: list[dict[str, str]] = []
    if images is None:
        return encoded
    if isinstance(images, Mapping):
        for img_id, val in sorted(images.items(), key=lambda kv: str(kv[0])):
            if val is None:
                continue
            bboxes = (text_bboxes_by_id or {}).get(str(img_id)) or text_bboxes
            redacted = redact_image_regions(
                val,
                text_bboxes=bboxes,
                redact_header_footer=redact_header_footer,
            )
            encoded.append(
                {
                    "id": str(img_id),
                    "png_b64": base64.b64encode(redacted).decode("ascii"),
                }
            )
    else:
        for idx, val in enumerate(images):
            if val is None:
                continue
            img_id = f"img_{idx}"
            bboxes = (text_bboxes_by_id or {}).get(img_id) or text_bboxes
            redacted = redact_image_regions(
                val,
                text_bboxes=bboxes,
                redact_header_footer=redact_header_footer,
            )
            encoded.append(
                {
                    "id": img_id,
                    "png_b64": base64.b64encode(redacted).decode("ascii"),
                }
            )
    return encoded


def judge_candidates(
    alias: str,
    job_dir: Path | str | None,
    mode_id: str,
    candidate_ids: Sequence[str],
    sanitized_thumbnails: Mapping[str, bytes | Path | str] | None,
    config: AssistConfig | None = None,
    *,
    tracker: AssistTracker | None = None,
    forbidden_tokens: Sequence[str] | None = None,
    text_bboxes_by_id: Mapping[str, Sequence[Sequence[float | int]]] | None = None,
) -> dict[str, Any]:
    """S2 bounded candidate re-ranking within the same expression group."""
    cfg = config or AssistConfig()
    det_order = [str(cid) for cid in candidate_ids]

    if "s2" not in cfg.enabled_nodes or len(det_order) <= 1:
        if tracker is not None:
            tracker.record("disabled", 0)
        return {
            "ordered_ids": det_order,
            "assist_status": "disabled",
            "cache_hit": False,
            "llm_call_delta": 0,
        }

    if cfg.client_fn is None:
        if tracker is not None:
            tracker.record("degraded", 0)
        return {
            "ordered_ids": det_order,
            "assist_status": "degraded",
            "cache_hit": False,
            "llm_call_delta": 0,
        }

    if tracker is not None and tracker.llm_call_count >= cfg.max_calls_per_job:
        tracker.record("degraded", 0)
        return {
            "ordered_ids": det_order,
            "assist_status": "degraded",
            "cache_hit": False,
            "llm_call_delta": 0,
        }

    filtered_thumbs = (
        {pid: sanitized_thumbnails[pid] for pid in det_order if pid in sanitized_thumbnails}
        if sanitized_thumbnails
        else {}
    )
    outbound = sanitize_outbound_payload(
        {
            "node": "s2",
            "mode_id": mode_id,
            "candidate_ids": det_order,
            "images": _encode_redacted_images(filtered_thumbs, text_bboxes_by_id=text_bboxes_by_id),
        },
        forbidden_tokens=forbidden_tokens,
    )

    cfile = _cache_path(alias, "s2", outbound)
    cached = _read_cache(cfile)
    if cached is not None and isinstance(cached.get("ordered_ids"), list):
        c_ids = [str(x) for x in cached["ordered_ids"]]
        if len(c_ids) == len(det_order) and len(set(c_ids)) == len(det_order) and set(c_ids) == set(det_order):
            if tracker is not None:
                tracker.record("active", 0)
            return {
                "ordered_ids": c_ids,
                "assist_status": "active",
                "cache_hit": True,
                "llm_call_delta": 0,
            }

    resp, attempted = _invoke_client(cfg, outbound)
    delta = 1 if attempted else 0

    if resp is None or not isinstance(resp.get("ordered_ids"), list):
        if tracker is not None:
            tracker.record("degraded", delta)
        return {
            "ordered_ids": det_order,
            "assist_status": "degraded",
            "cache_hit": False,
            "llm_call_delta": delta,
        }

    raw_ids = resp["ordered_ids"]
    if any(not isinstance(x, str) for x in raw_ids):
        if tracker is not None:
            tracker.record("degraded", delta)
        return {
            "ordered_ids": det_order,
            "assist_status": "degraded",
            "cache_hit": False,
            "llm_call_delta": delta,
        }

    if len(raw_ids) != len(det_order) or len(set(raw_ids)) != len(det_order) or set(raw_ids) != set(det_order):
        if tracker is not None:
            tracker.record("degraded", delta)
        return {
            "ordered_ids": det_order,
            "assist_status": "degraded",
            "cache_hit": False,
            "llm_call_delta": delta,
        }

    result_ids = list(raw_ids)
    _write_cache(cfile, {"ordered_ids": result_ids})
    if tracker is not None:
        tracker.record("active", delta)
    return {
        "ordered_ids": result_ids,
        "assist_status": "active",
        "cache_hit": False,
        "llm_call_delta": delta,
    }


def describe_rhetoric(
    alias: str,
    job_dir: Path | str | None,
    expression_id: str,
    sanitized_png: bytes | Path | str | None,
    sanitized_summary: Mapping[str, Any] | None,
    config: AssistConfig | None = None,
    *,
    tracker: AssistTracker | None = None,
    forbidden_tokens: Sequence[str] | None = None,
    text_bboxes: Sequence[Sequence[float | int]] | None = None,
) -> dict[str, Any]:
    """S3 optional visual rhetoric & soft_recommendations (never modifies hard_taboos or geometry)."""
    cfg = config or AssistConfig()

    if "s3" not in cfg.enabled_nodes:
        if tracker is not None:
            tracker.record("disabled", 0)
        return {
            "visual_rhetoric": None,
            "soft_recommendations": [],
            "assist_status": "disabled",
            "cache_hit": False,
            "llm_call_delta": 0,
        }

    if cfg.client_fn is None or (tracker is not None and tracker.llm_call_count >= cfg.max_calls_per_job):
        if tracker is not None:
            tracker.record("degraded", 0)
        return {
            "visual_rhetoric": None,
            "soft_recommendations": [],
            "assist_status": "degraded",
            "cache_hit": False,
            "llm_call_delta": 0,
        }

    images = _encode_redacted_images(
        [sanitized_png] if sanitized_png is not None else [],
        text_bboxes=text_bboxes,
    )
    outbound = sanitize_outbound_payload(
        {
            "node": "s3",
            "expression_id": expression_id,
            "summary": dict(sanitized_summary or {}),
            "images": images,
        },
        forbidden_tokens=forbidden_tokens,
    )

    cfile = _cache_path(alias, "s3", outbound)
    cached = _read_cache(cfile)
    if cached is not None and isinstance(cached.get("soft_recommendations"), list):
        if tracker is not None:
            tracker.record("active", 0)
        return {
            "visual_rhetoric": cached.get("visual_rhetoric"),
            "soft_recommendations": list(cached["soft_recommendations"]),
            "assist_status": "active",
            "cache_hit": True,
            "llm_call_delta": 0,
        }

    resp, attempted = _invoke_client(cfg, outbound)
    delta = 1 if attempted else 0

    if resp is None:
        if tracker is not None:
            tracker.record("degraded", delta)
        return {
            "visual_rhetoric": None,
            "soft_recommendations": [],
            "assist_status": "degraded",
            "cache_hit": False,
            "llm_call_delta": delta,
        }

    # Reject any overreach attempting to inject/override hard_taboos or geometry/slot constraints
    if any(k in resp for k in _RHEOTRIC_OVERREACH_KEYS):
        if tracker is not None:
            tracker.record("degraded", delta)
        return {
            "visual_rhetoric": None,
            "soft_recommendations": [],
            "assist_status": "degraded",
            "cache_hit": False,
            "llm_call_delta": delta,
        }

    soft_raw = resp.get("soft_recommendations", [])
    if not isinstance(soft_raw, list) or any(not isinstance(x, str) for x in soft_raw):
        if tracker is not None:
            tracker.record("degraded", delta)
        return {
            "visual_rhetoric": None,
            "soft_recommendations": [],
            "assist_status": "degraded",
            "cache_hit": False,
            "llm_call_delta": delta,
        }

    vr = resp.get("visual_rhetoric")
    if vr is not None and not isinstance(vr, (str, dict)):
        if tracker is not None:
            tracker.record("degraded", delta)
        return {
            "visual_rhetoric": None,
            "soft_recommendations": [],
            "assist_status": "degraded",
            "cache_hit": False,
            "llm_call_delta": delta,
        }

    soft_recs = [s.strip() for s in soft_raw if s.strip()]
    _write_cache(cfile, {"visual_rhetoric": vr, "soft_recommendations": soft_recs})
    if tracker is not None:
        tracker.record("active", delta)
    return {
        "visual_rhetoric": vr,
        "soft_recommendations": soft_recs,
        "assist_status": "active",
        "cache_hit": False,
        "llm_call_delta": delta,
    }


def inspect_trials(
    alias: str,
    job_dir: Path | str | None,
    variant_id: str,
    sanitized_trial_pngs: Sequence[bytes | Path | str] | Mapping[str, bytes | Path | str] | None,
    deterministic_gate: Mapping[str, Any],
    config: AssistConfig | None = None,
    *,
    tracker: AssistTracker | None = None,
    forbidden_tokens: Sequence[str] | None = None,
    text_bboxes: Sequence[Sequence[float | int]] | None = None,
) -> dict[str, Any]:
    """S5 optional visual trial inspection. Can only append soft_warnings; never flips red->green."""
    cfg = config or AssistConfig()

    if "s5" not in cfg.enabled_nodes:
        if tracker is not None:
            tracker.record("disabled", 0)
        return {
            "soft_warnings": [],
            "assist_status": "disabled",
            "cache_hit": False,
            "llm_call_delta": 0,
        }

    if cfg.client_fn is None or (tracker is not None and tracker.llm_call_count >= cfg.max_calls_per_job):
        if tracker is not None:
            tracker.record("degraded", 0)
        return {
            "soft_warnings": [],
            "assist_status": "degraded",
            "cache_hit": False,
            "llm_call_delta": 0,
        }

    outbound = sanitize_outbound_payload(
        {
            "node": "s5",
            "variant_id": variant_id,
            "deterministic_gate": dict(deterministic_gate),
            "images": _encode_redacted_images(sanitized_trial_pngs, text_bboxes=text_bboxes),
        },
        forbidden_tokens=forbidden_tokens,
    )

    cfile = _cache_path(alias, "s5", outbound)
    cached = _read_cache(cfile)
    if cached is not None and isinstance(cached.get("soft_warnings"), list):
        if tracker is not None:
            tracker.record("active", 0)
        return {
            "soft_warnings": list(cached["soft_warnings"]),
            "assist_status": "active",
            "cache_hit": True,
            "llm_call_delta": 0,
        }

    resp, attempted = _invoke_client(cfg, outbound)
    delta = 1 if attempted else 0

    if resp is None:
        if tracker is not None:
            tracker.record("degraded", delta)
        return {
            "soft_warnings": [],
            "assist_status": "degraded",
            "cache_hit": False,
            "llm_call_delta": delta,
        }

    # Hard red-line: forbid any attempt to flip deterministic red/failed gate to green/pass
    det_failed = (deterministic_gate.get("status") == "red") or (deterministic_gate.get("passed") is False)
    attempts_flip = (
        ("passed" in resp and resp.get("passed") is True and det_failed)
        or (str(resp.get("status", "")).lower() in ("green", "pass", "passed") and det_failed)
        or ("gate_override" in resp)
        or ("waive_red_flags" in resp)
        or ("skip_ack" in resp)
    )
    if attempts_flip:
        if tracker is not None:
            tracker.record("degraded", delta)
        return {
            "soft_warnings": [],
            "assist_status": "degraded",
            "cache_hit": False,
            "llm_call_delta": delta,
        }

    raw_warnings = resp.get("soft_warnings", [])
    if not isinstance(raw_warnings, list):
        if tracker is not None:
            tracker.record("degraded", delta)
        return {
            "soft_warnings": [],
            "assist_status": "degraded",
            "cache_hit": False,
            "llm_call_delta": delta,
        }

    normalized_warnings: list[dict[str, str]] = []
    for item in raw_warnings:
        if isinstance(item, str) and item.strip():
            normalized_warnings.append({"code": "LLM_VISUAL_WARNING", "message": item.strip()})
        elif isinstance(item, dict) and isinstance(item.get("message"), str) and item["message"].strip():
            normalized_warnings.append(
                {
                    "code": str(item.get("code") or "LLM_VISUAL_WARNING"),
                    "message": item["message"].strip(),
                }
            )
        else:
            if tracker is not None:
                tracker.record("degraded", delta)
            return {
                "soft_warnings": [],
                "assist_status": "degraded",
                "cache_hit": False,
                "llm_call_delta": delta,
            }

    _write_cache(cfile, {"soft_warnings": normalized_warnings})
    if tracker is not None:
        tracker.record("active", delta)
    return {
        "soft_warnings": normalized_warnings,
        "assist_status": "active",
        "cache_hit": False,
        "llm_call_delta": delta,
    }
