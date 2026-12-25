"""Minimal Ed25519 (RFC 8032) — sign and verify with no third-party package.

Only two operations matter here:

* :func:`verify` runs inside the shipped app (once per launch) and is given
  nothing but the *public* key.
* :func:`sign` runs in the author's ``tools/make_key.py``, where the private
  seed lives — that file never reaches the installer.

The maths is the reference algorithm (extended twisted-Edwards coordinates,
double-and-add).  It is not constant-time, which is fine here: the app only
verifies public data, and signing happens on the author's own machine.
"""
from __future__ import annotations

import hashlib

_P = 2**255 - 19
_L = 2**252 + 27742317777372353535851937790883648493
_D = -121665 * pow(121666, _P - 2, _P) % _P
_I = pow(2, (_P - 1) // 4, _P)


def _inv(x: int) -> int:
    return pow(x, _P - 2, _P)


def _recover_x(y: int, sign: int) -> int | None:
    xx = (y * y - 1) * _inv(_D * y * y + 1)
    x = pow(xx, (_P + 3) // 8, _P)
    if (x * x - xx) % _P != 0:
        x = (x * _I) % _P
    if (x * x - xx) % _P != 0:
        return None
    if (x & 1) != sign:
        x = _P - x
    return x


_BY = 4 * _inv(5) % _P
_BX = _recover_x(_BY, 0)
if _BX is None:  # pragma: no cover - the base point always exists
    raise RuntimeError("Ed25519 base point is off the curve")
_B = (_BX, _BY, 1, (_BX * _BY) % _P)


def _add(p1: tuple, p2: tuple) -> tuple:
    """Extended-coordinate point addition (RFC 8032 §5.1.4)."""
    x1, y1, z1, t1 = p1
    x2, y2, z2, t2 = p2
    a = (y1 - x1) * (y2 - x2) % _P
    b = (y1 + x1) * (y2 + x2) % _P
    c = t1 * 2 * _D * t2 % _P
    d = z1 * 2 * z2 % _P
    e = b - a
    f = d - c
    g = d + c
    h = b + a
    return (e * f % _P, g * h % _P, f * g % _P, e * h % _P)


def _negate(point: tuple) -> tuple:
    x, y, z, t = point
    return (-x % _P, y, z, -t % _P)


def _multiply(point: tuple, scalar: int) -> tuple:
    result = (0, 1, 1, 0)
    addend = point
    while scalar > 0:
        if scalar & 1:
            result = _add(result, addend)
        addend = _add(addend, addend)
        scalar >>= 1
    return result


def _encode(point: tuple) -> bytes:
    x, y, z, _ = point
    z_inv = _inv(z)
    x = x * z_inv % _P
    y = y * z_inv % _P
    return (y | ((x & 1) << 255)).to_bytes(32, "little")


def _decode(data: bytes) -> tuple | None:
    if len(data) != 32:
        return None
    value = int.from_bytes(data, "little")
    sign = value >> 255
    y = value & ((1 << 255) - 1)
    if y >= _P:
        return None
    x = _recover_x(y, sign)
    if x is None:
        return None
    return (x, y, 1, x * y % _P)


def _expand(seed: bytes) -> tuple[int, bytes]:
    """(clamped scalar, prefix) for a 32-byte private seed."""
    digest = hashlib.sha512(seed).digest()
    scalar = int.from_bytes(digest[:32], "little")
    scalar &= (1 << 254) - 8
    scalar |= 1 << 254
    return scalar, digest[32:]


def public_key(seed: bytes) -> bytes:
    """The 32-byte public key that belongs to a 32-byte private seed."""
    if len(seed) != 32:
        raise ValueError("Ed25519 seed must be 32 bytes")
    scalar, _ = _expand(seed)
    return _encode(_multiply(_B, scalar))


def sign(seed: bytes, message: bytes) -> bytes:
    """64-byte deterministic signature (RFC 8032 §5.1.6)."""
    if len(seed) != 32:
        raise ValueError("Ed25519 seed must be 32 bytes")
    scalar, prefix = _expand(seed)
    key = _encode(_multiply(_B, scalar))
    r = int.from_bytes(hashlib.sha512(prefix + message).digest(), "little") % _L
    big_r = _encode(_multiply(_B, r))
    k = int.from_bytes(hashlib.sha512(big_r + key + message).digest(), "little") % _L
    s = (r + k * scalar) % _L
    return big_r + s.to_bytes(32, "little")


def verify(key: bytes, message: bytes, signature: bytes) -> bool:
    """True only for a signature this key really produced over `message`."""
    if len(key) != 32 or len(signature) != 64:
        return False
    public_point = _decode(key)
    r_point = _decode(signature[:32])
    if public_point is None or r_point is None:
        return False
    s = int.from_bytes(signature[32:], "little")
    if s >= _L:
        return False
    h = int.from_bytes(hashlib.sha512(signature[:32] + key + message).digest(), "little") % _L
    check = _add(_multiply(_B, s), _negate(_multiply(public_point, h)))
    return _encode(check) == signature[:32]
