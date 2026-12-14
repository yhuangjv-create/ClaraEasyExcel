"""Concrete formulas — import them once to register into the registry."""
from . import (
    averageif as averageif,
)
from . import (
    concatenate as concatenate,
)
from . import (
    core as core,
)
from . import (
    countif as countif,
)
from . import (
    countifs as countifs,
)
from . import (
    countunique as countunique,
)
from . import (
    find as find,
)
from . import (
    iferror as iferror,
)
from . import (
    ifs as ifs,
)
from . import (
    index_match as index_match,
)
from . import (
    left_right_mid as left_right_mid,
)
from . import (
    multilookup as multilookup,
)
from . import (
    now_today as now_today,
)
from . import (
    subtotal as subtotal,
)
from . import (
    sumif as sumif,
)
from . import (
    sumifs as sumifs,
)
from . import (
    vlookup as vlookup,
)
from . import (
    xlookup as xlookup,
)
from .base import register_alias as register_alias

# Excel function aliases that share a guided card with a sibling function.
for _alias, _canonical in {
    "RIGHT": "LEFT",
    "MID": "LEFT",
    "SEARCH": "FIND",
    "INDEX": "INDEX_MATCH",
    "MATCH": "INDEX_MATCH",
    "NOW": "NOW_TODAY",
    "TODAY": "NOW_TODAY",
}.items():
    register_alias(_alias, _canonical)

# Register the official long tail only after every guided alias is available.
from . import catalog as catalog  # noqa: E402
