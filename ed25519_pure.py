# -*- coding: utf-8 -*-
"""
Triển khai chuẩn mật mã chữ ký số bất đối xứng Ed25519 (RFC 8032) thuần Python
(không cần cài thư viện bên ngoài, dùng trực tiếp hashlib.sha512 của Python).
  - Khóa bí mật (seed 32 byte) chỉ nằm ở Tool Tạo Mã của quản trị viên.
  - Phần mềm gửi đi chỉ giữ Khóa công khai (32 byte) để xác thực chữ ký 64 byte.
"""

from __future__ import annotations

import hashlib

_P = 2**255 - 19
_L = 2**252 + 27742317777372353535851937790883648493
_D = (-121665 * pow(121666, _P - 2, _P)) % _P
_I = pow(2, (_P - 1) // 4, _P)


def _sha512(data: bytes) -> bytes:
    return hashlib.sha512(data).digest()


def _xrecover(y: int) -> int:
    xx = (y * y - 1) * pow(_D * y * y + 1, _P - 2, _P) % _P
    x = pow(xx, (_P + 3) // 8, _P)
    if (x * x - xx) % _P != 0:
        x = (x * _I) % _P
    if x % 2 != 0:
        x = _P - x
    return x


_BY = (4 * pow(5, _P - 2, _P)) % _P
_BX = _xrecover(_BY)
if _BX % 2 != 0:
    _BX = _P - _BX
_B = (_BX % _P, _BY % _P, 1, (_BX * _BY) % _P)
_IDENT = (0, 1, 1, 0)


def _point_add(p1, p2):
    x1, y1, z1, t1 = p1
    x2, y2, z2, t2 = p2
    a = ((y1 - x1) * (y2 - x2)) % _P
    b = ((y1 + x1) * (y2 + x2)) % _P
    c = (2 * _D * t1 * t2) % _P
    d = (2 * z1 * z2) % _P
    e = (b - a) % _P
    f = (d - c) % _P
    g = (d + c) % _P
    h = (b + a) % _P
    return ((e * f) % _P, (g * h) % _P, (f * g) % _P, (e * h) % _P)


def _scalar_mult(s: int, pt):
    res = _IDENT
    addend = pt
    while s > 0:
        if s & 1:
            res = _point_add(res, addend)
        addend = _point_add(addend, addend)
        s >>= 1
    return res


def _point_compress(pt) -> bytes:
    x, y, z, _ = pt
    zinv = pow(z, _P - 2, _P)
    x = (x * zinv) % _P
    y = (y * zinv) % _P
    y_bytes = bytearray(y.to_bytes(32, "little"))
    if x & 1:
        y_bytes[31] |= 0x80
    return bytes(y_bytes)


def _point_decompress(enc: bytes):
    if len(enc) != 32:
        return None
    y_int = int.from_bytes(enc, "little")
    sign = (y_int >> 255) & 1
    y = y_int & ((1 << 255) - 1)
    if y >= _P:
        return None
    u = (y * y - 1) % _P
    v = (_D * y * y + 1) % _P
    # x^2 = u / v mod p
    v3 = (v * v * v) % _P
    v7 = (v3 * v3 * v) % _P
    x = (u * v3 * pow((u * v7) % _P, (_P - 5) // 8, _P)) % _P
    vx2 = (v * x * x) % _P
    if vx2 == (-u) % _P:
        x = (x * _I) % _P
    elif vx2 != u:
        return None
    if x == 0 and sign == 1:
        return None
    if (x & 1) != sign:
        x = _P - x
    return (x, y, 1, (x * y) % _P)


def _point_equal(p1, p2) -> bool:
    x1, y1, z1, _ = p1
    x2, y2, z2, _ = p2
    if (x1 * z2 - x2 * z1) % _P != 0:
        return False
    if (y1 * z2 - y2 * z1) % _P != 0:
        return False
    return True


def _clamp_scalar(h32: bytes) -> int:
    arr = bytearray(h32)
    arr[0] &= 248
    arr[31] &= 127
    arr[31] |= 64
    return int.from_bytes(arr, "little")


def ed25519_publickey(seed32: bytes) -> bytes:
    """Sinh khóa công khai 32 byte từ khóa bí mật 32 byte."""
    if len(seed32) != 32:
        raise ValueError("Ed25519 seed phải đúng 32 byte.")
    h = _sha512(seed32)
    a = _clamp_scalar(h[:32])
    return _point_compress(_scalar_mult(a, _B))


def ed25519_sign(seed32: bytes, message: bytes) -> bytes:
    """Ký thông điệp bằng khóa bí mật 32 byte, trả về chữ ký 64 byte theo RFC 8032."""
    if len(seed32) != 32:
        raise ValueError("Ed25519 seed phải đúng 32 byte.")
    h = _sha512(seed32)
    a = _clamp_scalar(h[:32])
    prefix = h[32:]
    pub = _point_compress(_scalar_mult(a, _B))

    r = int.from_bytes(_sha512(prefix + message), "little") % _L
    r_enc = _point_compress(_scalar_mult(r, _B))
    k = int.from_bytes(_sha512(r_enc + pub + message), "little") % _L
    s = (r + k * a) % _L
    return r_enc + s.to_bytes(32, "little")


def ed25519_verify(pub32: bytes, message: bytes, sig64: bytes) -> bool:
    """Xác thực chữ ký 64 byte bằng khóa công khai 32 byte theo RFC 8032."""
    if len(pub32) != 32 or len(sig64) != 64:
        return False
    a_pt = _point_decompress(pub32)
    r_pt = _point_decompress(sig64[:32])
    if a_pt is None or r_pt is None:
        return False
    s = int.from_bytes(sig64[32:], "little")
    if s >= _L:
        return False
    k = int.from_bytes(_sha512(sig64[:32] + pub32 + message), "little") % _L
    lhs = _scalar_mult(s, _B)
    rhs = _point_add(r_pt, _scalar_mult(k, a_pt))
    return _point_equal(lhs, rhs)
