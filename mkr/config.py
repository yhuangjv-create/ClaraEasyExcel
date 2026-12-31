"""Persistent config (language, window geometry, recent formulas, ...).

Storage location rules:
  - If the EXE directory is writable (PyInstaller frozen) → <exe-dir>/config.json (portable)
  - Otherwise → %APPDATA%/ClaraEasyExcel/config.json
"""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path

_CONFIG_FILENAME = "config.json"
_APPNAME = "ClaraEasyExcel"

# Default window colour — the “deep purple” preset.  "auto" = Windows accent.
DEFAULT_THEME = "#5C2D91"

# Feature kinds the home screen can remember.
_FEATURE_KINDS = ("formula", "vba")
_MAX_RECENT_FEATURES = 50
_DEFAULT_RECENT_LIMIT = 6
_MAX_RECENT_LIMIT = 50


def _clean_feature(raw) -> dict | None:
    """Validate one stored feature entry; None when it is unusable."""
    if not isinstance(raw, dict):
        return None
    kind = str(raw.get("kind") or "")
    # Names are stored upper-case: the same feature can arrive as the registry
    # key ("MERGEFOLDERWORKBOOKS") or the class name ("MergeFolderWorkbooks"),
    # and both must collapse into one entry.
    name = str(raw.get("name") or "").strip().upper()
    if kind not in _FEATURE_KINDS or not name:
        return None
    args_raw = raw.get("args")
    args: dict[str, str] = {}
    if isinstance(args_raw, dict):
        args = {str(k): str(v) for k, v in args_raw.items() if v is not None}
    try:
        step = max(0, int(raw.get("step") or 0))
    except (TypeError, ValueError):
        step = 0
    return {"kind": kind, "name": name, "args": args, "step": step}


def _clean_feature_list(raw) -> list[dict]:
    """Newest-first, de-duplicated [(kind, name)] entries."""
    entries: list[dict] = []
    if not isinstance(raw, list):
        return entries
    for item in raw:
        entry = _clean_feature(item)
        if entry is None:
            continue
        key = (entry["kind"], entry["name"])
        if any((e["kind"], e["name"]) == key for e in entries):
            continue
        entries.append({"kind": entry["kind"], "name": entry["name"]})
    return entries[:_MAX_RECENT_FEATURES]


class Config:
    _instance: "Config | None" = None

    def __init__(self) -> None:
        self.lang: str = "zh"
        self.window_geom: tuple[int, int, int, int] | None = None  # x, y, w, h
        self.recent_formulas: list[str] = []  # formula names recently used
        # Last used feature with the parameters that were filled in, so the
        # next launch can reopen exactly where the user stopped:
        # {"kind": "formula"|"vba", "name": ..., "args": {...}, "step": int}
        self.last_feature: dict | None = None
        # Recently used features, newest first: [{"kind", "name"}]
        self.recent_features: list[dict] = []
        # How many of them the home screen shows (1–50), like the “Recent”
        # settings of a file menu.
        self.recent_limit: int = _DEFAULT_RECENT_LIMIT
        # “Don't show recent items” — the list is kept, only the block hides.
        self.recent_hidden: bool = False
        # Which screen the app was on when it last closed: "home" | "feature"
        self.open_page: str = "home"
        self.auto_connect: bool = True
        self.theme: str = DEFAULT_THEME  # "#RRGGBB", or "auto" = Windows accent
        # Look for a newer build on the public release page at start-up (opt-in).
        self.auto_check_update: bool = False
        # Version the user dismissed in the update dialog — ask again only after
        # a *newer* release shows up, never for the same one twice.
        self.skipped_update_version: str = ""

        self._path = self._resolve_path()
        self.load()

    # ---------- singleton ----------
    @classmethod
    def get(cls) -> "Config":
        if cls._instance is None:
            cls._instance = cls()
        return cls._instance

    # ---------- path resolution ----------
    @staticmethod
    def _resolve_path() -> Path:
        if getattr(sys, "frozen", False):  # PyInstaller
            base = Path(sys.executable).parent
        else:
            base = Path(__file__).resolve().parent.parent

        target = base / _CONFIG_FILENAME
        try:
            # test writability
            test = target.with_suffix(".write_test")
            test.write_text("ok", encoding="utf-8")
            test.unlink()
            return target
        except OSError:
            pass

        # fallback to %APPDATA%
        appdata = os.environ.get("APPDATA") or str(Path.home() / "AppData" / "Roaming")
        target = Path(appdata) / _APPNAME / _CONFIG_FILENAME
        target.parent.mkdir(parents=True, exist_ok=True)
        return target

    # ---------- load / save ----------
    def load(self) -> None:
        if not self._path.exists():
            return
        try:
            data = json.loads(self._path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            return
        self.lang = data.get("lang", "zh")
        self.auto_connect = bool(data.get("auto_connect", True))
        self.theme = str(data.get("theme", DEFAULT_THEME))
        self.auto_check_update = bool(data.get("auto_check_update", False))
        self.skipped_update_version = str(data.get("skipped_update_version", "") or "")
        self.recent_formulas = list(data.get("recent_formulas", []))
        self.last_feature = _clean_feature(data.get("last_feature"))
        self.recent_features = _clean_feature_list(data.get("recent_features"))
        try:
            self.recent_limit = min(
                _MAX_RECENT_LIMIT, max(1, int(data.get("recent_limit", _DEFAULT_RECENT_LIMIT)))
            )
        except (TypeError, ValueError):
            self.recent_limit = _DEFAULT_RECENT_LIMIT
        self.recent_hidden = bool(data.get("recent_hidden", False))
        self.open_page = "feature" if str(data.get("open_page", "home")) == "feature" else "home"
        geom = data.get("window_geom")
        if isinstance(geom, list) and len(geom) == 4:
            self.window_geom = tuple(geom)

    def save(self) -> None:
        data = {
            "lang": self.lang,
            "auto_connect": self.auto_connect,
            "theme": self.theme,
            "auto_check_update": self.auto_check_update,
            "skipped_update_version": self.skipped_update_version,
            "recent_formulas": self.recent_formulas[-10:],
            "last_feature": self.last_feature,
            "recent_features": self.recent_features[:_MAX_RECENT_FEATURES],
            "recent_limit": self.recent_limit,
            "recent_hidden": self.recent_hidden,
            "open_page": self.open_page,
            "window_geom": list(self.window_geom) if self.window_geom else None,
        }
        try:
            self._path.parent.mkdir(parents=True, exist_ok=True)
            self._path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        except OSError:
            pass  # best effort — never crash the app

    # ---------- helpers ----------
    def add_recent(self, formula_name: str) -> None:
        if formula_name in self.recent_formulas:
            self.recent_formulas.remove(formula_name)
        self.recent_formulas.insert(0, formula_name)
        self.recent_formulas = self.recent_formulas[:10]
        self.save()

    def remember_feature(
        self, kind: str, name: str, args: dict[str, str] | None = None, *, step: int = 0
    ) -> None:
        """Mark a feature as used: newest in the recent list, and the last state."""
        name = str(name).strip().upper()
        if kind not in _FEATURE_KINDS or not name:
            return
        self.recent_features = [
            e for e in self.recent_features if (e.get("kind"), e.get("name")) != (kind, name)
        ]
        self.recent_features.insert(0, {"kind": kind, "name": name})
        self.recent_features = self.recent_features[:_MAX_RECENT_FEATURES]
        self.last_feature = {
            "kind": kind,
            "name": name,
            "args": dict(args or {}),
            "step": max(0, int(step)),
        }
        self.open_page = "feature"
        self.save()

    def remember_home(self) -> None:
        """The app was closed while the user was on the home screen."""
        self.open_page = "home"
        self.save()

    def remove_recent_feature(self, kind: str, name: str) -> None:
        """Drop one feature from the recent list (right-click → remove)."""
        key = (kind, str(name).strip().upper())
        self.recent_features = [
            e for e in self.recent_features if (e.get("kind"), e.get("name")) != key
        ]
        self.save()

    def clear_recent_features(self) -> None:
        """“Clear recent items” — keep the feature counters, drop the list."""
        self.recent_features = []
        self.save()
