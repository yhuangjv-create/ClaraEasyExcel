"""VBA template engine.

Templates are deterministic, reviewed procedures — the same philosophy as the
formula registry: parameters come from a wizard, code is assembled from a
known-good body, and a static validator blocks unsafe output before insertion.
"""
from mkr.vba.base import (
    VbaArg,
    VbaIssue,
    VbaTemplate,
    all_template_names,
    get_template,
    register,
)
from mkr.vba.validate import check_code

from . import templates as templates  # noqa: E402,F401 — registers every template

__all__ = [
    "VbaArg",
    "VbaIssue",
    "VbaTemplate",
    "all_template_names",
    "check_code",
    "get_template",
    "register",
]
