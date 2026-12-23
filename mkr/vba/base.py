"""VBA template base class + registry.

Each template implements:
  1. Bilingual metadata (title, description, tips)
  2. args()     — the fields shown in the setup form
  3. build()    — the complete module source (without Attribute VB_Name)
  4. validate() — argument checks that must pass before code generation
"""
from __future__ import annotations

from dataclasses import dataclass, field


@dataclass
class VbaArg:
    """One field in the VBA setup form."""

    key: str
    zh_label: str
    en_label: str
    zh_hint: str = ""
    en_hint: str = ""
    default: str = ""
    kind: str = "text"  # "text" | "choice" | "multi"
    # For "choice": show every option as a radio dot with its label instead of
    # tucking them into a dropdown (better when the wording is what matters).
    radios: bool = False
    # (value, zh label, en label)
    choices: list[tuple[str, str, str]] = field(default_factory=list)
    required: bool = False
    # Optional semantic role so the GUI can prefill a field from the live
    # Excel state.  "source_file" → the frontmost open workbook's full path.
    # "excel_file" → the path box accepts a file dragged from Explorer.
    role: str = ""
    # For role="excel_file": also prefill from the frontmost open workbook,
    # like role="source_file" does.
    autofill_source: bool = False


@dataclass
class VbaIssue:
    """A static-check finding."""

    severity: str  # "error" | "warning"
    zh_message: str
    en_message: str
    line: int | None = None


class VbaTemplate:
    """Base class for one reviewed VBA procedure."""

    name: str = ""
    level: str = "simple"  # simple | intermediate | advanced
    popularity: int = 500
    zh_title: str = ""
    en_title: str = ""
    zh_desc: str = ""
    en_desc: str = ""
    zh_tips: list[str] = []
    en_tips: list[str] = []
    # False for folder-level templates that build their own output file:
    # "Run now" then works without any workbook open in Excel.
    needs_workbook: bool = True
    # Argument keys that must not be auto-filled from an Excel selection,
    # e.g. an optional column filter that is usually left blank.
    no_pick: frozenset[str] = frozenset()
    # False when the result is a set of files the user does not need to look at
    # right away (batch conversion): Excel is closed again after a successful
    # standalone run instead of being left open on an empty window.
    preview_after_run: bool = True
    # Optional side-by-side form layout: each inner list is one column of arg
    # keys, top to bottom.  Args not listed are shown below at full width.
    form_columns: list[list[str]] = []
    # True when the form shows "Import settings" / "Export settings" buttons
    # that save and restore the field values as a small JSON file.
    supports_config: bool = False

    @property
    def module_name(self) -> str:
        return f"Clara_{self.name}"

    def args(self) -> list[VbaArg]:
        raise NotImplementedError

    def build(self, **kwargs) -> str:
        """Return the complete standard-module source."""
        raise NotImplementedError

    def validate(self, values: dict[str, str]) -> list[str]:
        """Return human-readable argument errors (bilingual, one per line)."""
        return []


_LEVEL_RANK = {"simple": 0, "intermediate": 1, "advanced": 2}
_REGISTRY: dict[str, VbaTemplate] = {}


def register(name: str):
    """Class decorator — register a VbaTemplate under `name`."""

    def _decorator(cls: type) -> type:
        if not issubclass(cls, VbaTemplate):
            raise TypeError("register() expects a VbaTemplate subclass")
        instance = cls()
        _REGISTRY[name.upper()] = instance
        return cls

    return _decorator


def get_template(name: str) -> VbaTemplate | None:
    return _REGISTRY.get(str(name).strip().upper())


def all_template_names() -> list[str]:
    """Template keys in beginner-task frequency order, then name."""
    return sorted(
        _REGISTRY,
        key=lambda key: (
            _LEVEL_RANK.get(_REGISTRY[key].level, 9),
            _REGISTRY[key].popularity,
            key,
        ),
    )


def template_instance(name: str) -> VbaTemplate | None:
    """Alias kept explicit for callers that want the object, not the key."""
    return get_template(name)
