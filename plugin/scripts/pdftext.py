"""Best-effort PDF text, one list of lines per page. Standard library only.

Used to verify a model's extraction (is the quoted line really on the cited page?), not to
extract figures. Reads content streams that are uncompressed or use FlateDecode, ASCII85Decode
or ASCIIHexDecode (alone or chained, as ReportLab writes them), with simple (single-byte) fonts.
A page it can't read returns None, so callers say "couldn't verify" instead of guessing. That covers
an unknown filter, a font whose codes it can't map (Type0 / Identity-H) and a page with no text at
all (a scan): none of those can prove a quote is absent.
"""

import binascii
import re
import zlib
from pathlib import Path

import safeio

OBJ_RE = re.compile(rb"(\d+)\s+0\s+obj(.*?)endobj", re.S)
WS = b" \t\r\n\f\x00"
DELIM = b"()<>[]{}/%"


def _string(raw):
    out, i = bytearray(), 0
    while i < len(raw):
        ch = raw[i]
        if ch == 0x5C and i + 1 < len(raw):  # backslash
            nx = raw[i + 1]
            esc = {ord("n"): 10, ord("r"): 13, ord("t"): 9, ord("b"): 8, ord("f"): 12}
            if nx in esc:
                out.append(esc[nx]); i += 2; continue
            if 0x30 <= nx <= 0x37:
                m = re.match(rb"[0-7]{1,3}", raw[i + 1:i + 4])
                out.append(int(m.group(0), 8) & 255); i += 1 + len(m.group(0)); continue
            if nx in (0x0A, 0x0D):                     # a line continuation: no character
                i += 2
                if nx == 0x0D and i < len(raw) and raw[i] == 0x0A:
                    i += 1
                continue
            out.append(nx); i += 2; continue
        out.append(ch); i += 1
    # Simple fonts are almost always WinAnsi (cp1252): 0x80-0x9F are – — ‘ ’ “ ” › and friends, not controls.
    return "".join(bytes([b]).decode("cp1252", "ignore") or chr(b) for b in out)


def _hex(raw):
    h = re.sub(rb"[^0-9A-Fa-f]", b"", raw)
    if len(h) % 2:
        h += b"0"
    return _string(binascii.unhexlify(h).replace(b"\\", b"\\\\"))


# ---------------------------------------------------------------- content-stream tokens

def _tokens(data):
    """(kind, value) for each token: num, str, name, op, '[' , ']'. Inline images are skipped."""
    i, n = 0, len(data)
    while i < n:
        c = data[i:i + 1]
        if c in (b" ", b"\t", b"\r", b"\n", b"\f", b"\x00"):
            i += 1
        elif c == b"%":
            while i < n and data[i:i + 1] not in (b"\r", b"\n"):
                i += 1
        elif c == b"(":
            depth, j = 1, i + 1
            while j < n and depth:
                ch = data[j:j + 1]
                if ch == b"\\":
                    j += 2
                    continue
                depth += {b"(": 1, b")": -1}.get(ch, 0)
                j += 1
            yield "str", _string(data[i + 1:j - 1])
            i = j
        elif data[i:i + 2] == b"<<" or data[i:i + 2] == b">>":
            yield "op", data[i:i + 2].decode()
            i += 2
        elif c == b"<":
            j = data.find(b">", i)
            j = n if j < 0 else j
            yield "str", _hex(data[i + 1:j])
            i = j + 1
        elif c in (b"[", b"]", b"{", b"}"):
            yield c.decode(), None
            i += 1
        elif c == b"/":
            j = i + 1
            while j < n and data[j] not in WS and data[j] not in DELIM:
                j += 1
            yield "name", data[i + 1:j].decode("latin-1")
            i = j
        else:
            j = i
            while j < n and data[j] not in WS and data[j] not in DELIM:
                j += 1
            if j == i:
                i += 1
                continue
            word = data[i:j]
            i = j
            if re.fullmatch(rb"[-+]?(\d+\.?\d*|\.\d+)", word):
                yield "num", float(word)
            elif word == b"ID":                       # inline image data: skip to EI
                k = re.compile(rb"\sEI(?=[\s/]|$)").search(data, i)
                i = k.end() if k else n
            else:
                yield "op", word.decode("latin-1")


def _text_runs(content, fonts_ok=lambda name: True):
    """[(x, y, seq, text)]: every string shown, placed by the text and line matrices (Tm, Td, TD, T*, TL,
    ' and "). Raises _Unmappable when a string is shown in a font this reader can't map to characters."""
    runs, ops, seq = [], [], 0
    lx = ly = 0.0
    sx = sy = 1.0
    lead = 0.0
    font = None
    arr = None
    for kind, val in _tokens(content):
        if kind == "[":
            arr = []
            continue
        if kind == "]":
            ops.append(("arr", arr or []))
            arr = None
            continue
        if arr is not None:
            arr.append((kind, val))
            continue
        if kind != "op":
            ops.append((kind, val))
            continue
        nums = [v for k, v in ops if k == "num"]
        if val == "BT":
            lx = ly = 0.0
            sx = sy = 1.0
        elif val == "Tf":
            names = [v for k, v in ops if k == "name"]
            font = names[-1] if names else font
        elif val == "TL" and nums:
            lead = nums[-1]
        elif val == "Tm" and len(nums) >= 6:
            a, b, c, d, e, f = nums[-6:]
            sx, sy = (a or 1.0), (d or 1.0)
            lx, ly = e, f
        elif val in ("Td", "TD") and len(nums) >= 2:
            tx, ty = nums[-2:]
            if val == "TD":
                lead = -ty
            lx += tx * sx
            ly += ty * sy
        elif val == "T*":
            ly -= lead * sy
        elif val in ("Tj", "'", '"', "TJ"):
            if val in ("'", '"'):
                ly -= lead * sy
            if val == "TJ":
                arrs = [v for k, v in ops if k == "arr"]
                parts = []
                for k, v in (arrs[-1] if arrs else []):
                    if k == "str":
                        parts.append(v)
                    elif k == "num" and v <= -250:     # a wide negative kern is a word space
                        parts.append(" ")
                text = "".join(parts)
            else:
                strs = [v for k, v in ops if k == "str"]
                text = strs[-1] if strs else ""
            if text:
                if not fonts_ok(font):
                    raise _Unmappable(font)
                runs.append((lx, ly, seq, text))
                seq += 1
        ops = []
    return runs


class _Unmappable(Exception):
    pass


# ---------------------------------------------------------------- objects, streams, fonts

def _a85(s):
    """ASCII85 (Adobe) without its <~ ~> markers and whitespace: 'z' is four zero bytes. None if malformed."""
    out, group = bytearray(), []
    for ch in s:
        if ch == 0x7A and not group:                     # 'z'
            out += b"\0\0\0\0"
            continue
        if not 33 <= ch <= 117:
            return None
        group.append(ch - 33)
        if len(group) == 5:
            n = 0
            for v in group:
                n = n * 85 + v
            if n > 0xFFFFFFFF:
                return None
            out += n.to_bytes(4, "big")
            group = []
    if group:
        if len(group) == 1:
            return None
        k = len(group)
        n = 0
        for v in group + [84] * (5 - k):
            n = n * 85 + v
        out += (n & 0xFFFFFFFF).to_bytes(4, "big")[:k - 1]
    return bytes(out)


def _decode(body, raw):
    """Apply the stream's filters in order. None for a filter this reader doesn't know."""
    head = body.split(b"stream", 1)[0]
    m = re.search(rb"/Filter\s*(\[[^\]]*\]|/\w+)", head)
    filters = re.findall(rb"/(\w+)", m.group(1)) if m else []
    for f in filters:
        if f in (b"FlateDecode", b"Fl"):
            try:
                raw = safeio.inflate(raw)
            except (zlib.error, safeio.Refused):
                return None
        elif f in (b"ASCII85Decode", b"A85"):
            s = re.sub(rb"\s", b"", raw)
            if s.startswith(b"<~"):
                s = s[2:]
            s = s.split(b"~>", 1)[0]
            raw = _a85(s)
            if raw is None:
                return None
        elif f in (b"ASCIIHexDecode", b"AHx"):
            s = re.sub(rb"[^0-9A-Fa-f]", b"", raw.split(b">", 1)[0])
            raw = binascii.unhexlify(s + (b"0" if len(s) % 2 else b""))
        else:
            return None
    return raw


def pages(path):
    safeio.check_size(path)
    data = Path(path).read_bytes()
    objs = {int(m.group(1)): m.group(2) for m in OBJ_RE.finditer(data)}

    def stream(num):
        """The object's decoded stream; None when it is missing or can't be decoded."""
        body = objs.get(num)
        if body is None:
            return None
        m = re.search(rb"stream\r?\n", body)
        if not m:
            return None
        raw = body[m.end():]
        end = raw.rfind(b"endstream")
        raw = raw[:end] if end >= 0 else raw
        ln = re.search(rb"/Length\s+(\d+)(?!\s+\d+\s+R)", body[:m.start()])
        if ln and int(ln.group(1)) <= len(raw):
            raw = raw[:int(ln.group(1))]
        elif raw.endswith(b"\r\n"):
            raw = raw[:-2]
        elif raw.endswith((b"\n", b"\r")):
            raw = raw[:-1]
        return _decode(body, raw)

    def deref(b):
        m = re.fullmatch(rb"\s*(\d+)\s+0\s+R\s*", b or b"")
        return objs.get(int(m.group(1)), b"") if m else (b or b"")

    def dict_value(body, key):
        """The value after /key: a referenced object's body, or an inline << >> dictionary."""
        m = re.search(rb"/" + key + rb"\s*(\d+\s+0\s+R|<<)", body or b"")
        if not m:
            return None
        if m.group(1) != b"<<":
            return deref(m.group(1))
        depth, i = 0, m.start(1)
        while i < len(body):
            if body[i:i + 2] == b"<<":
                depth += 1
                i += 2
                continue
            if body[i:i + 2] == b">>":
                depth -= 1
                i += 2
                if depth == 0:
                    return body[m.start(1):i]
                continue
            i += 1
        return body[m.start(1):]

    def unmappable(font_body):
        return bool(re.search(rb"/Subtype\s*/Type0", font_body) or re.search(rb"/Encoding\s*/Identity-[HV]", font_body))

    page_nums = [n for n, b in sorted(objs.items()) if re.search(rb"/Type\s*/Page(?!s)", b)]
    root = next((b for b in objs.values() if re.search(rb"/Type\s*/Pages", b) and b"/Kids" in b), None)
    if root:
        kids = [int(k) for k in re.findall(rb"(\d+)\s+0\s+R", re.search(rb"/Kids\s*\[(.*?)\]", root, re.S).group(1))]
        page_nums = [k for k in kids if k in objs] or page_nums
    parents = {n: b for n, b in objs.items() if re.search(rb"/Type\s*/Pages", b)}
    out = []
    for pn in page_nums:
        body = objs[pn]
        res = dict_value(body, b"Resources")
        if res is None:                                  # inherited from the page tree
            pm = re.search(rb"/Parent\s+(\d+)\s+0\s+R", body)
            res = dict_value(parents.get(int(pm.group(1)), b""), b"Resources") if pm else None
        fonts = {}
        fd = dict_value(res, b"Font") if res else None
        for name, num in re.findall(rb"/([^\s/<>\[\]()]+)\s+(\d+)\s+0\s+R", fd or b""):
            fonts[name.decode("latin-1")] = objs.get(int(num), b"")
        cm = re.search(rb"/Contents\s*(\[(.*?)\]|(\d+)\s+0\s+R)", body, re.S)
        refs = [int(x) for x in re.findall(rb"(\d+)\s+0\s+R", cm.group(2))] if cm and cm.group(2) else \
               ([int(cm.group(3))] if cm else [])
        content = b""
        unreadable = False
        for r in refs:
            s = stream(r)
            if s is None:
                unreadable = True
            else:
                content += s + b"\n"
        try:
            runs = _text_runs(content, lambda f: not unmappable(fonts.get(f, b"")))
        except _Unmappable:
            out.append(None)
            continue
        if unreadable or not runs:     # a stream it couldn't read, or no text at all (a scan): can't verify
            out.append(None)
            continue
        lines = {}
        for x, y, seq, t in runs:
            lines.setdefault(round(y), []).append((x, seq, t))
        out.append([re.sub(r"\s+", " ", " ".join(t for _, _, t in sorted(v))).strip()
                    for _, v in sorted(lines.items(), key=lambda kv: -kv[0])])
    return out


def norm(s):
    return re.sub(r"\s+", " ", s.replace(",", "")).strip().lower()


def verify(path, page, quote):
    """True / False if the quoted text is / isn't on the page; None if the page can't be read."""
    ps = pages(path)
    if page < 1 or page > len(ps) or ps[page - 1] is None:
        return None
    text = norm(" \n ".join(ps[page - 1]))
    q = norm(quote)
    if q in text:
        return True
    # A generator that places each word (or glyph) on its own can split or join words differently.
    return re.sub(r"\s", "", q) in re.sub(r"\s", "", text)
