"""Minimal pure-Python QR Code (Byte mode, ECC-L) SVG generator for UPI payment links."""

from __future__ import annotations

from xml.sax.saxutils import escape

# Reed-Solomon GF(256) with primitive polynomial 0x11D
_EXP = [0] * 512
_LOG = [0] * 256
_x = 1
for _i in range(255):
    _EXP[_i] = _x
    _LOG[_x] = _i
    _x <<= 1
    if _x & 0x100:
        _x ^= 0x11D
for _i in range(255, 512):
    _EXP[_i] = _EXP[_i - 255]


def _gf_mul(a: int, b: int) -> int:
    if a == 0 or b == 0:
        return 0
    return _EXP[_LOG[a] + _LOG[b]]


def _rs_gen_poly(deg: int) -> list[int]:
    poly = [1]
    for i in range(deg):
        nxt = [0] * (len(poly) + 1)
        g = _EXP[i]
        for j, c in enumerate(poly):
            nxt[j] ^= c
            nxt[j + 1] ^= _gf_mul(c, g)
        poly = nxt
    return poly


def _rs_encode(data: list[int], ecc_len: int) -> list[int]:
    gen = _rs_gen_poly(ecc_len)
    res = data + [0] * ecc_len
    for i in range(len(data)):
        coef = res[i]
        if coef != 0:
            for j in range(len(gen)):
                res[i + j] ^= _gf_mul(gen[j], coef)
    return res[len(data) :]


# Version capacities (Version, total_codewords, data_codewords_L, ecc_per_block_L, num_blocks_L, align_pos)
_VERSIONS = [
    (2, 44, 34, 10, 1, [6, 18]),
    (3, 70, 55, 15, 1, [6, 22]),
    (4, 100, 80, 20, 1, [6, 26]),
    (5, 134, 108, 26, 1, [6, 30]),
    (6, 172, 136, 18, 2, [6, 34]),
]


def _encode_qr_matrix(text: str) -> list[list[bool]]:
    raw = text.encode("utf-8")
    chosen = None
    for ver, tot, data_cw, ecc_blk, n_blk, align in _VERSIONS:
        # Byte mode: 4 bits mode + 8 bits len + 8*N bits + 4 bits terminator
        if len(raw) + 2 <= data_cw:
            chosen = (ver, tot, data_cw, ecc_blk, n_blk, align)
            break
    if chosen is None:
        raw = raw[:134]
        chosen = _VERSIONS[-1]

    ver, _, data_cw, ecc_blk, n_blk, align = chosen
    size = 17 + 4 * ver

    bits: list[int] = []
    # Mode 0100 (Byte)
    bits.extend([0, 1, 0, 0])
    for b in range(7, -1, -1):
        bits.append((len(raw) >> b) & 1)
    for byte in raw:
        for b in range(7, -1, -1):
            bits.append((byte >> b) & 1)
    # Terminator
    for _ in range(min(4, data_cw * 8 - len(bits))):
        bits.append(0)
    while len(bits) % 8 != 0:
        bits.append(0)

    cw: list[int] = []
    for i in range(0, len(bits), 8):
        val = 0
        for b in bits[i : i + 8]:
            val = (val << 1) | b
        cw.append(val)
    pad_bytes = [0xEC, 0x11]
    idx = 0
    while len(cw) < data_cw:
        cw.append(pad_bytes[idx % 2])
        idx += 1

    # Split into blocks and compute ECC
    blk_size = data_cw // n_blk
    data_blocks: list[list[int]] = []
    ecc_blocks: list[list[int]] = []
    pos = 0
    for _ in range(n_blk):
        blk = cw[pos : pos + blk_size]
        pos += blk_size
        data_blocks.append(blk)
        ecc_blocks.append(_rs_encode(blk, ecc_blk))

    final_cw: list[int] = []
    for i in range(blk_size):
        for blk in data_blocks:
            final_cw.append(blk[i])
    for i in range(ecc_blk):
        for eblk in ecc_blocks:
            final_cw.append(eblk[i])

    # Build matrix
    mat: list[list[bool | None]] = [[None] * size for _ in range(size)]
    reserved = [[False] * size for _ in range(size)]

    def set_mod(r: int, c: int, val: bool, res: bool = True) -> None:
        if 0 <= r < size and 0 <= c < size:
            mat[r][c] = val
            if res:
                reserved[r][c] = True

    def place_finder(r0: int, c0: int) -> None:
        for r in range(-1, 8):
            for c in range(-1, 8):
                if 0 <= r0 + r < size and 0 <= c0 + c < size:
                    in_outer = 0 <= r <= 6 and 0 <= c <= 6 and (r in (0, 6) or c in (0, 6))
                    in_inner = 2 <= r <= 4 and 2 <= c <= 4
                    set_mod(r0 + r, c0 + c, in_outer or in_inner, True)

    place_finder(0, 0)
    place_finder(0, size - 7)
    place_finder(size - 7, 0)

    # Alignment pattern
    for r in align:
        for c in align:
            if reserved[r][c]:
                continue
            for dr in range(-2, 3):
                for dc in range(-2, 3):
                    val = max(abs(dr), abs(dc)) in (0, 2)
                    set_mod(r + dr, c + dc, val, True)

    # Timing patterns
    for i in range(8, size - 8):
        val = (i % 2) == 0
        if not reserved[6][i]:
            set_mod(6, i, val, True)
        if not reserved[i][6]:
            set_mod(i, 6, val, True)

    # Dark module & reserve format info
    set_mod(4 * ver + 9, 8, True, True)
    for i in range(9):
        if not reserved[8][i]:
            reserved[8][i] = True
        if not reserved[i][8]:
            reserved[i][8] = True
    for i in range(8):
        reserved[8][size - 1 - i] = True
        reserved[size - 1 - i][8] = True

    # Place data bits
    bit_stream = [(byte >> b) & 1 for byte in final_cw for b in range(7, -1, -1)]
    b_idx = 0
    up = True
    col = size - 1
    while col > 0:
        if col == 6:
            col -= 1
        rows = range(size - 1, -1, -1) if up else range(size)
        for r in rows:
            for dc in (0, -1):
                c = col + dc
                if not reserved[r][c]:
                    bit = bit_stream[b_idx] if b_idx < len(bit_stream) else 0
                    b_idx += 1
                    # Mask pattern 0: (r + c) % 2 == 0
                    masked = bool(bit) ^ ((r + c) % 2 == 0)
                    mat[r][c] = masked
        up = not up
        col -= 2

    # Format info for ECC-L (01) + Mask 0 (000) -> 0b01000 -> BCH = 0x77C4 (111011111000100)
    fmt = 0b111011111000100
    for i in range(6):
        val = bool((fmt >> (14 - i)) & 1)
        mat[8][i] = val
        mat[size - 1 - i][8] = val
    mat[8][7] = bool((fmt >> 8) & 1)
    mat[8][8] = bool((fmt >> 7) & 1)
    mat[7][8] = bool((fmt >> 6) & 1)
    for i in range(6):
        val = bool((fmt >> (5 - i)) & 1)
        mat[5 - i][8] = val
        mat[8][size - 6 + i] = val
    mat[8][size - 8] = bool((fmt >> 7) & 1)
    mat[8][size - 7] = bool((fmt >> 6) & 1)

    return [[bool(cell) for cell in row] for row in mat]


def generate_qr_svg(data: str, box_size: int = 6, border: int = 3) -> str:
    """Return a crisp SVG string for the given payload."""
    matrix = _encode_qr_matrix(data)
    n = len(matrix)
    dim = (n + 2 * border) * box_size
    rects = []
    for r, row in enumerate(matrix):
        for c, on in enumerate(row):
            if on:
                x = (c + border) * box_size
                y = (r + border) * box_size
                rects.append(f'<rect x="{x}" y="{y}" width="{box_size}" height="{box_size}"/>')
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {dim} {dim}" '
        f'width="{dim}" height="{dim}" role="img" aria-label="{escape(data)}">'
        f'<rect width="{dim}" height="{dim}" fill="#ffffff"/>'
        f'<g fill="#0f172a">{"".join(rects)}</g></svg>'
    )
