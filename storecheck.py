#!/usr/bin/env python3
"""storecheck: list differences between store exports. Standard library only.

  storecheck.py recon   --orders O --invoices I --map MAP.json --out DIR
  storecheck.py catalog --supplier S --template T --map MAP.json --out DIR

It lists rows to look at. It does not decide what is right and it changes nothing
in any store or accounting system. Inputs: .csv or .xlsx (first sheet).
"""
import argparse, contextlib, csv, io, json, os, re, sys, zipfile, posixpath, zlib
import xml.etree.ElementTree as ET
from decimal import Decimal, InvalidOperation

__version__ = "0.1.18"
ROW = "\x00row"  # row-number key: a header cannot contain NUL, so no user column can collide
AR = str.maketrans("٠١٢٣٤٥٦٧٨٩٫٬", "0123456789.,")
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}


class UserError(Exception):
    pass


def clip(v, n=200):
    """Shorten an untrusted value for messages and finding details; flatten control characters."""
    v = re.sub(r"[\x00-\x1f\x7f]+", " ", str(v))
    return v if len(v) <= n else v[:n] + f"... ({len(v) - n} more characters)"


# ---------- reading ----------
# Limits. Tests and users can change them on the module (storecheck.MAX_ROWS = ...).
MAX_FILE_MB = 50        # size of the file on disk
MAX_PART_MB = 100       # decompressed size of any one part inside an .xlsx
MAX_ROWS = 200000       # data rows per file
MAX_CELLS = 3000000     # rows x columns
WARNINGS = []           # notes about the files just read (shown on screen and in summary.md)
MAX_DATA_MB = 200       # total text in all cells of one file (memory budget)
MAX_COLS = 1000
MAX_SHARED_STRINGS = 1000000


def _limit(n_mb):
    return int(n_mb * 1024 * 1024)


class _Capped:
    """File-like wrapper that refuses to hand out more than `cap` bytes."""

    def __init__(self, f, cap, label):
        self.f, self.left, self.label, self.tail = f, cap, label, b""

    def read(self, n=-1):
        data = self.f.read(65536 if n is None or n < 0 else min(n, 65536))
        window = self.tail + data
        if b"<!DOCTYPE" in window or b"<!ENTITY" in window:
            raise UserError(f"{self.label}: contains a DOCTYPE/entity declaration, refusing to read it")
        self.tail = window[-16:]
        self.left -= len(data)
        if self.left < 0:
            raise UserError(f"{self.label}: more than {MAX_PART_MB} MB after unzipping, refusing to read it")
        return data

    def close(self):
        self.f.close()


def _col(ref):
    m = re.match(r"[A-Z]+", ref or "")
    if not m or len(m.group(0)) > 3:
        raise ValueError("bad cell reference")
    n = 0
    for ch in m.group(0):
        n = n * 26 + ord(ch) - 64
    return n - 1


def _xml_stream(z, name, path):
    info = z.getinfo(name)
    if info.file_size > _limit(MAX_PART_MB):
        raise UserError(f"{path}: part {name} is {info.file_size // 1048576} MB after unzipping (limit {MAX_PART_MB} MB)")
    with z.open(name) as head:  # quick refusal; the stream wrapper checks every byte as well
        if b"<!DOCTYPE" in head.read(65536):
            raise UserError(f"{path}: part {name} contains a DOCTYPE declaration, refusing to read it")
    return _Capped(z.open(name), _limit(MAX_PART_MB), f"{path}:{name}")


META_MAX_MB = 2  # workbook.xml and its relationships are tiny; anything bigger is refused, never read


def _read_meta(z, name, path):
    """Read a small workbook metadata part with the same protections as the data parts:
    declared size and real bytes are capped, DOCTYPE/entity declarations refused."""
    cap = _limit(META_MAX_MB)
    if z.getinfo(name).file_size > cap:
        raise UserError(f"{clip(path)}: part {name} is larger than {META_MAX_MB} MB after unzipping, refusing to read it")
    buf, total = [], 0
    with z.open(name) as f:
        while True:
            c = f.read(65536)
            if not c:
                break
            total += len(c)
            if total > cap:
                raise UserError(f"{clip(path)}: part {name} is larger than {META_MAX_MB} MB after unzipping, refusing to read it")
            buf.append(c)
    data = b"".join(buf)
    if b"<!DOCTYPE" in data or b"<!ENTITY" in data:
        raise UserError(f"{clip(path)}: part {name} contains a DOCTYPE/entity declaration, refusing to read it")
    return data


def _first_sheet(z, names, path):
    """The workbook's first tab, found through workbook.xml and its relationships. If that cannot be
    resolved the file is refused: guessing by file name can read the wrong tab and give a wrong answer."""
    sheets = [n for n in names if re.match(r"xl/worksheets/sheet\d+\.xml$", n)]
    if not sheets:
        raise UserError(f"{clip(path)}: no worksheet found")
    if "xl/workbook.xml" not in names:
        if len(sheets) == 1:
            return sheets[0]
        raise UserError(f"{clip(path)}: the workbook has no tab list and several sheets, so the first tab cannot be told. Save it again as .xlsx or CSV")
    why = "tab list not found"
    try:
        wb = ET.fromstring(_read_meta(z, "xl/workbook.xml", path))
        first = wb.find("m:sheets/m:sheet", NS)
        rid = first.get("{%s}id" % NS["r"]) if first is not None else None
        if rid:
            rels = ET.fromstring(_read_meta(z, "xl/_rels/workbook.xml.rels", path))
            for rel in rels:
                if rel.get("Id") == rid:
                    t = posixpath.normpath((rel.get("Target") or "").lstrip("/"))
                    if not t.startswith("xl/"):
                        t = posixpath.normpath("xl/" + t)
                    if t in names:
                        return t
            why = "the first tab points to a sheet that is not in the file"
    except (ET.ParseError, OSError, KeyError, zipfile.BadZipFile, zlib.error, AttributeError) as e:
        why = f"workbook metadata unreadable ({type(e).__name__})"
    raise UserError(f"{clip(path)}: cannot tell which sheet is the first tab ({why}). Save it again as .xlsx or CSV rather than risk reading the wrong sheet")


def iter_xlsx(path):
    """Yield rows (lists of str) from the first sheet, with size caps and clean errors."""
    nof = 0
    try:
        z = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError):
        raise UserError(f"{path}: not a valid .xlsx file")
    try:
        with z:
            names = z.namelist()
            ss = []
            if "xl/sharedStrings.xml" in names:
                cur = None
                with contextlib.closing(_xml_stream(z, "xl/sharedStrings.xml", path)) as src:
                    for ev, el in ET.iterparse(src, events=("start", "end")):
                        if ev == "start" and el.tag == "{%s}si" % NS["m"]:
                            cur = []
                        elif ev == "end" and el.tag == "{%s}t" % NS["m"] and cur is not None:
                            cur.append(el.text or "")
                        elif ev == "end" and el.tag == "{%s}si" % NS["m"]:
                            ss.append("".join(cur or []))
                            cur = None
                            el.clear()
                            if len(ss) > MAX_SHARED_STRINGS:
                                raise UserError(f"{path}: more than {MAX_SHARED_STRINGS} shared strings")
            with contextlib.closing(_xml_stream(z, _first_sheet(z, names, path), path)) as src:
                for ev, r in ET.iterparse(src, events=("end",)):
                    if r.tag != "{%s}row" % NS["m"]:
                        continue
                    row, pos = [], 0
                    for c in r.findall("m:c", NS):
                        i = _col(c.get("r")) if c.get("r") else pos
                        if i >= MAX_COLS:
                            raise UserError(f"{path}: more than {MAX_COLS} columns")
                        row.extend([""] * (i - len(row)))
                        t, v = c.get("t"), c.find("m:v", NS)
                        if t == "inlineStr":
                            val = "".join(x.text or "" for x in c.iter("{%s}t" % NS["m"]))
                        elif v is None:
                            val = ""
                            if c.find("m:f", NS) is not None:
                                nof += 1   # a formula the file never calculated: its value is unknown, not empty
                        elif t == "s":
                            idx = int(v.text)
                            if idx < 0 or idx >= len(ss):
                                raise ValueError("shared string index out of range")
                            val = ss[idx]
                        else:
                            val = v.text or ""
                        if i < len(row):
                            row[i] = val
                        else:
                            row.append(val)
                        pos = i + 1
                    r.clear()
                    yield row
            if nof and (msg := f"{clip(path, 80)}: {nof} formula cell(s) have no saved result (the file was never calculated in Excel), so they are blank here and their value is unknown. Open the file in Excel, save it, and run again.") not in WARNINGS:
                WARNINGS.append(msg)
    except UserError:
        raise
    except (ET.ParseError, ValueError, KeyError, IndexError, TypeError, AttributeError,
            zipfile.BadZipFile, NotImplementedError, RuntimeError, OSError) as e:
        raise UserError(f"{clip(path)}: damaged or unsupported .xlsx ({type(e).__name__}: {clip(e)})")


def _sniff_encoding(path):
    with open(path, "rb") as f:
        head = f.read(65536)
    if head.startswith((b"\xff\xfe", b"\xfe\xff")):
        return ["utf-16"]
    if b"\x00" in head:
        raise UserError(f"{path}: looks like a binary or UTF-16 file without a BOM. Save it as CSV UTF-8 and try again")
    import codecs
    dec = codecs.getincrementaldecoder("utf-8-sig")()
    try:
        with open(path, "rb") as f:
            for chunk in iter(lambda: f.read(1 << 20), b""):
                dec.decode(chunk)
            dec.decode(b"", final=True)
        return ["utf-8-sig"]
    except UnicodeDecodeError:
        return ["cp1256"]


def iter_csv(path):
    encs = _sniff_encoding(path)
    for k, enc in enumerate(encs):
        try:
            with open(path, "r", encoding=enc, errors="strict", newline="") as f:
                sample = f.read(4096)
                f.seek(0)
                try:
                    dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
                except csv.Error:
                    dialect = csv.excel
                for row in csv.reader(f, dialect):
                    yield row
                return
        except UnicodeDecodeError:
            if k == len(encs) - 1:
                raise UserError(f"{path}: cannot decode the file text")
            continue
        except csv.Error as e:
            raise UserError(f"{clip(path)}: CSV problem ({clip(e)})")


def iter_rows(path):
    if not os.path.exists(path):
        raise UserError(f"file not found: {path}")
    if os.path.getsize(path) > _limit(MAX_FILE_MB):
        raise UserError(f"{path}: file is larger than {MAX_FILE_MB} MB, split it first")
    return iter_xlsx(path) if path.lower().endswith(".xlsx") else iter_csv(path)


def read_table(path):
    """Return (header, list of dict rows). Row numbers count the rows that have data, header = row 1. Empty rows are skipped, so a number can be lower than the Excel row."""
    header, out, cells, seen, chars = None, [], 0, 0, 0
    # A cp1256 retry restarts the generator, so collect afresh each time it is created.
    for r in iter_rows(path):
        if not any(c.strip() for c in r):
            continue
        if header is None:
            header = [h.strip() for h in r]
            if len(header) > MAX_COLS:
                raise UserError(f"{path}: more than {MAX_COLS} columns")
            if header.count("") > 1:
                raise UserError(f"{clip(path)}: more than one column has no name in the header; name them so no data is lost")
            names = [h for h in header if h]
            dup = sorted({h for h in names if names.count(h) > 1})
            if dup:
                raise UserError(f"{clip(path)}: the column name \"{clip(dup[0], 80)}\" appears more than once; rename one so no data is lost")
            seen = 1
            continue
        seen += 1
        if len(out) >= MAX_ROWS:
            raise UserError(f"{path}: more than {MAX_ROWS} rows, split the file")
        cells += len(header)
        if cells > MAX_CELLS:
            raise UserError(f"{path}: more than {MAX_CELLS} cells, split the file")
        r = list(r) + [""] * (len(header) - len(r))
        vals = [c.strip() for c in r]
        chars += sum(len(v) for v in vals)
        if chars > MAX_DATA_MB * 1024 * 1024:
            raise UserError(f"{clip(path)}: more than {MAX_DATA_MB} MB of text in the cells, split the file")
        d = dict(zip(header, vals))
        d["\x00row"] = seen
        out.append(d)
    if header is None:
        raise UserError(f"{path}: file is empty")
    return header, out


def read_header(path):
    for r in iter_rows(path):
        if any(c.strip() for c in r):
            return [h.strip() for h in r]
    raise UserError(f"{path}: file is empty")


def load_map(path):
    try:
        with open(path, encoding="utf-8-sig") as f:
            m = json.load(f)
    except (OSError, ValueError) as e:
        raise UserError(f"cannot read map file {clip(path)}: {clip(e)}")
    if not isinstance(m, dict):
        raise UserError(f"map file {path}: top level must be a JSON object")
    return m


def map_get(m, path, *keys, kind=dict):
    """Fetch m[k1][k2]... with a clear error. Checks the final type."""
    cur = m
    for k in keys:
        if not isinstance(cur, dict) or k not in cur:
            raise UserError(f'map file {path}: missing key "{"/".join(keys)}"')
        cur = cur[k]
    if not isinstance(cur, kind):
        raise UserError(f'map file {path}: "{"/".join(keys)}" must be a {kind.__name__}')
    return cur


def need(header, name, what, path):
    if name not in header:
        raise UserError(f'{clip(path)}: column "{clip(name, 80)}" ({what}) not found. Columns present: {clip(", ".join(header), 400)}')


# ---------- value helpers ----------
_CUR = {"egp", "le", "l.e", "l.e.", "sar", "sr", "usd", "aed", "eur", "gbp", "kwd", "qar", "bhd", "omr", "jod",
        "\u062c\u0646\u064a\u0647", "\u062c.\u0645", "\u062c.\u0645.", "\u0631.\u0633", "\u0631.\u0633.", "\u0631\u064a\u0627\u0644",
        "\u062f\u0631\u0647\u0645", "\u062f.\u0625"}
_LAB = r"[^\W\d_]+(?:\.[^\W\d_]+)*\.?"
_SP = "[ \u202f\u2009\u00a0]"
_WHOLE = re.compile(r"^(?:(?P<pre>" + _LAB + r")\s*)?(?P<open>[-(]?)\s*(?P<num>\d{1,3}(?:" + _SP + r"\d{3})+(?P<dec>[.,]\d{1,2})?)\s*\)?(?:\s*(?P<post>" + _LAB + r"))?$")


def _join_groups(s):
    """Join space-grouped thousands ("1 234,50", "EGP 1 234") only when the whole cell is that one number plus
    at most one known currency label. Anything else ("#12 150", "12 100 pcs", "Qty 2 100") stays as separate
    numbers and is unreadable. A bare group with no label and no decimals whose first group has 2-3 digits
    ("100 200", "10 100") is ambiguous with two numbers, so it is also left unreadable."""
    m = _WHOLE.match(s.strip())
    if not m:
        return s
    labs = [x for x in (m.group("pre"), m.group("post")) if x]
    if len(labs) > 1 or any(x.lower() not in _CUR for x in labs):
        return s
    first = re.match(r"\d+", m.group("num")).group(0)
    if not labs and not m.group("dec") and len(first) > 1:
        return s
    return m.group(0).replace(m.group("num"), re.sub(_SP, "", m.group("num")))


def num(s):
    """Parse a money-like string. Returns Decimal or None.
    "(500)" is negative; the Unicode minus (U+2212) and dashes are read as "-".
    One currency label is ignored ("EGP 100", "100 \u062c.\u0645", "EGP.1000"); a cell holding two
    separate numbers ("Qty 2 Total 100", "1 \u062c.\u0645 000") is unreadable and returns None, never a guess."""
    if s is None:
        return None
    s = str(s).translate(AR).strip()
    if re.search(r"\d\s*[^\d\s.,()+-]\s*[+-]?\s*\d|0[xX]|_", s):
        return None   # any letter or symbol between digits ("1e3", fullwidth "1ｅ3", Cyrillic "1е3", "2\u00d7 3", "0x10") or "_" ("1_000") is not a money amount
    s = s.replace("\u2212", "-").replace("\u2012", "-").replace("\u2013", "-").replace("\u2014", "-")
    neg = bool(re.match(r"^[^\d()]*\(.*\)[^\d()]*$", s))
    if re.search(r"(?<![^\W\d_])(?:CR|DR)(?![^\W\d_])", s, re.I):
        return None   # any credit/debit marker ("50 CR", "CR 50") changes the sign: unreadable, not guessed
    s = _join_groups(s)
    s = re.sub(r"[^\W\d_]+(?:\.[^\W\d_]+)*\.?", " ", s)  # label runs: letters with attached . or , ("EGP.", "\u0631.\u0633")
    s = re.sub(r"[^\d\s.,()+-]", " ", s)            # any other stray symbol
    neg = neg or "-" in s
    toks = [t for t in s.split() if re.search(r"\d", t)]
    if len(toks) != 1:
        return None   # zero or two-plus separate numbers: unreadable
    s = toks[0].replace("(", "").replace(")", "").lstrip("+")
    if not s or s in "-.,":
        return None
    if "," in s and "." in s:
        s = s.replace(",", "") if s.rfind(".") > s.rfind(",") else s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".") if re.search(r",\d{1,2}$", s) else s.replace(",", "")
    try:
        v = Decimal(s)
    except InvalidOperation:
        return None
    if not v.is_finite():
        return None
    return -abs(v) if neg else v


def key(s):
    """Normalise an order reference: Arabic digits to ASCII, keep the letters so different references never merge.
    A reference that is just one number ("1001", "1001.0", "1,001") is used whole."""
    s = str(s).translate(AR).strip()
    if re.fullmatch(r"\d[\d,]*(\.0+)?", s):
        return s.split(".")[0].replace(",", "").lstrip("0") or "0"
    s = re.sub(r"\.0+$", "", s)  # float-ized reference such as "INV-1001.0"
    letters = re.sub(r"[\d\s\-_/#.]", "", s).casefold()
    m = re.findall(r"\d+", s)
    if not m:
        return s.casefold()
    # letters distinguish AB12 from ZX12; every digit group is kept, so 100-2001 never meets 555-2001;
    # a punctuation-only prefix ("#1001") means nothing
    digits = "|".join(g.lstrip("0") or "0" for g in m)
    return letters + "|" + digits if letters else digits


SAFE_CELLS = True  # --raw turns this off
_NUMLIKE = re.compile(r"^[-+]?[\d.,]+$")


def safe_cell(v):
    """Stop spreadsheets from running a cell as a formula: prefix an apostrophe when
    it starts with = + - @ (or tab / CR) and is not a plain number."""
    if isinstance(v, str) and v and v[0] in "=+-@\t\r" and not _NUMLIKE.match(v.translate(AR)):
        return "'" + v
    return v


def _open_out(path, encoding="utf-8-sig"):
    """Open an output file without following a symlink swapped in after the guard (no-op where unsupported)."""
    flags = os.O_WRONLY | os.O_CREAT | os.O_TRUNC
    if hasattr(os, "O_NOFOLLOW"):
        flags |= os.O_NOFOLLOW
    return os.fdopen(os.open(path, flags, 0o666), "w", newline="", encoding=encoding)


def write_csv(path, header, rows):
    with _open_out(path) as f:
        w = csv.DictWriter(f, fieldnames=header, extrasaction="ignore")
        w.writerow({h: (safe_cell(h) if SAFE_CELLS else h) for h in header})  # header cells can be formula-like too
        for r in rows:
            w.writerow({k: (safe_cell(v) if SAFE_CELLS else v) for k, v in r.items()})


# ---------- recon ----------
def refuse_overwrite(out_path, input_paths):
    """Refuse to write out_path when it is an input file, a hard link to one, or any symlink."""
    for inp in input_paths:
        if os.path.normcase(os.path.realpath(out_path)) == os.path.normcase(os.path.realpath(inp)):
            raise UserError(f"the output file {clip(out_path)} is your input file {clip(inp)}; choose a different --out folder so nothing is overwritten")
        try:
            if os.path.samefile(out_path, inp):
                raise UserError(f"the output file {clip(out_path)} is your input file {clip(inp)} (hard link); choose a different --out folder")
        except OSError:
            pass
    if os.path.islink(out_path):
        raise UserError(f"{clip(out_path)}: a symlink already exists there; refusing to write through it")


def _bad(raw):
    """Why an amount cell could not be used: a blank is unknown, never treated as 0."""
    return "is blank, so its value is unknown (not treated as 0)" if not str(raw).strip() else "is not a number"


def recon(a):
    m = load_map(a.map)
    oc, ic = map_get(m, a.map, "orders"), map_get(m, a.map, "invoices")
    for f in ("id", "total"):
        map_get(m, a.map, "orders", f, kind=str)
    for f in ("order_ref", "number", "total"):
        map_get(m, a.map, "invoices", f, kind=str)
    try:
        tol = Decimal(str(m.get("tolerance", "0.01")))
        if not tol.is_finite() or tol < 0:
            raise InvalidOperation
    except InvalidOperation:
        raise UserError(f'map file {a.map}: "tolerance" must be a number like 0.01')
    cancelled = {str(x).strip().lower() for x in map_get(m, a.map, "cancelled_statuses", kind=list)} if "cancelled_statuses" in m else set()
    del WARNINGS[:]
    oh, orders = read_table(a.orders)
    ih, invs = read_table(a.invoices)
    for f, what in (("id", "order id"), ("total", "order total")):
        need(oh, oc[f], what, a.orders)
    for f, what in (("order_ref", "reference to the store order"), ("number", "invoice number"), ("total", "invoice total")):
        need(ih, ic[f], what, a.invoices)
    has_status = isinstance(oc.get("status"), str) and oc.get("status") in oh

    unsure = set()   # keys whose rows cannot be told apart: reported, never calculated against a guess
    by_order, bad, raws_o, raws_i = {}, [], {}, {}
    for o in orders:
        if not o[oc["id"]].strip():
            bad.append(("missing_reference", o, None, "order has no id, it cannot be matched"))
            continue
        k = key(o[oc["id"]])
        raws_o.setdefault(k, set()).add(o[oc["id"]].strip())
        if k in by_order:
            bad.append(("duplicate_order_id", o, None, f"order id {clip(o[oc['id']])} also on row {by_order[k][ROW]}; amounts for this id were not checked"))
            unsure.add(k)
        by_order[k] = o
    by_inv = {}
    for i in invs:
        if not i[ic["order_ref"]].strip():
            bad.append(("missing_reference", None, i, "invoice has no order reference, it cannot be matched"))
            continue
        kk = key(i[ic["order_ref"]])
        raws_i.setdefault(kk, set()).add(i[ic["order_ref"]].strip())
        by_inv.setdefault(kk, []).append(i)
    # One key from different spellings inside one file is a real ambiguity: maybe one document typed
    # two ways, maybe two different ones. Flag it; cross-file spelling differences are normal.
    for k, rs in raws_o.items():
        if len(rs) > 1:
            unsure.add(k)
            bad.append(("ambiguous_ref", by_order.get(k), None,
                        "different order ids land on one key: " + ", ".join(sorted(rs)[:4])))
    for k, rs in raws_i.items():
        if len(rs) > 1:
            unsure.add(k)
            bad.append(("ambiguous_ref", None, (by_inv.get(k) or [None])[0],
                        "different invoice references land on one key: " + ", ".join(sorted(rs)[:4])))

    F = []  # findings

    def add(kind, o, i, detail):
        F.append({
            "finding": kind,
            "order_id": clip(o[oc["id"]], 80) if o else "",
            "order_row": o["\x00row"] if o else "",
            "order_total": clip(o[oc["total"]], 80) if o else "",
            "order_status": clip(o.get(oc.get("status", ""), ""), 80) if o else "",
            "invoice_number": clip(i[ic["number"]], 80) if i else "",
            "invoice_row": i["\x00row"] if i else "",
            "invoice_total": clip(i[ic["total"]], 80) if i else "",
            "detail": clip(detail, 400),
        })

    for kind, o, i, d in bad:
        add(kind, o, i, d)
    for k, o in by_order.items():
        st = o.get(oc["status"], "").strip().lower() if has_status else ""
        is_cancel = st in cancelled
        got = by_inv.get(k, [])
        ot = num(o[oc["total"]])
        if ot is None:
            add("unreadable_total", o, None, f'order total "{clip(o[oc["total"]])}" {_bad(o[oc["total"]])}')
        if not got:
            if not is_cancel:
                add("missing_invoice", o, None, "no invoice refers to this order")
            continue
        if is_cancel:
            add("cancelled_but_invoiced", o, got[0], f'order status "{clip(o[oc["status"]])}" but an invoice exists')
        if len(got) > 1:
            add("duplicate_invoice", o, got[0], f"{len(got)} invoices for one order: " + clip(", ".join(g[ic["number"]] for g in got), 300)
                + "; amounts were not checked, decide which invoice is right first")
            unsure.add(k)
        if k in unsure:
            continue   # several candidates: do not calculate against any one of them
        for g in got:
            it = num(g[ic["total"]])
            if it is None:
                add("unreadable_total", o, g, f'invoice total "{clip(g[ic["total"]])}" {_bad(g[ic["total"]])}')
            elif ot is not None and abs(it - ot) > tol and not is_cancel:
                add("amount_mismatch", o, g, f"order {ot} vs invoice {it}, difference {it - ot}")
    for k, lst in by_inv.items():
        if k not in by_order:
            for g in lst:
                add("orphan_invoice", None, g, f'invoice refers to order "{clip(g[ic["order_ref"]])}" which is not in the orders file')

    os.makedirs(a.out, exist_ok=True)
    for name in ("findings.csv", "summary.md"):
        refuse_overwrite(os.path.join(a.out, name), [a.orders, a.invoices])
    H = ["finding", "order_id", "order_row", "order_total", "order_status", "invoice_number", "invoice_row", "invoice_total", "detail"]
    write_csv(os.path.join(a.out, "findings.csv"), H, F)
    counts = {}
    for f in F:
        counts[f["finding"]] = counts.get(f["finding"], 0) + 1
    lines = ["# Reconciliation check", "",
             f"Orders read: {len(orders)}. Invoices read: {len(invs)}. Findings: {len(F)}.", ""]
    if not has_status:
        lines += ["Note: no order status column mapped, so cancelled orders were not told apart.", ""]
    for w in WARNINGS:
        lines += ["Warning: " + w, ""]
    for k in sorted(counts):
        lines.append(f"- {k}: {counts[k]}")
    lines += ["", "Row numbers count rows that have data (header is row 1); empty rows are skipped, so a number can be lower than the Excel row. This lists differences only.",
              "It does not say which side is right. Check each row in the store and the books.", ""]
    with _open_out(os.path.join(a.out, "summary.md"), encoding="utf-8") as f:
        f.write("\n".join(lines))
    for w in WARNINGS:
        print("warning:", w, file=sys.stderr)
    print("\n".join(lines))
    return F


# ---------- catalog ----------
def catalog(a):
    m = load_map(a.map)
    sup_cols = map_get(m, a.map, "columns")  # template column -> supplier column
    cat_map = {str(k).strip().lower(): v for k, v in (map_get(m, a.map, "categories") if "categories" in m else {}).items()}
    required = map_get(m, a.map, "required", kind=list) if "required" in m else []
    price_cols = map_get(m, a.map, "price_columns", kind=list) if "price_columns" in m else []
    for k in ("image_columns",):
        if k in m:
            map_get(m, a.map, k, kind=list)
    if "fixed" in m:
        map_get(m, a.map, "fixed")
    sku_col = m.get("sku_column")
    if not os.path.exists(a.template):
        raise UserError(f"file not found: {a.template}")
    th = read_header(a.template)
    sh, rows = read_table(a.supplier)
    for tcol, scol in sup_cols.items():
        if tcol not in th:
            raise UserError(f'template has no column "{clip(tcol, 80)}". Template columns: {clip(", ".join(th), 400)}')
        need(sh, scol, f'supplier column for "{tcol}"', a.supplier)
    out, review, seen = [], [], {}
    for r in rows:
        o = {c: "" for c in th}
        issues = []
        for tcol, scol in sup_cols.items():
            v = re.sub(r"\s+", " ", r[scol]).strip()
            if tcol in price_cols and v:
                n = num(v)
                if n is None:
                    issues.append(f'{clip(tcol, 80)}: "{clip(v)}" is not a number')
                    v = ""
                else:
                    if n < 0:
                        issues.append(f'{clip(tcol, 80)}: "{clip(v)}" is negative')
                    v = f"{n:.2f}"
            if tcol == sku_col:
                v = v.upper().replace(" ", "")
            if tcol == m.get("category_column") and v:
                v = cat_map.get(v.lower(), v)
            if tcol in m.get("image_columns", []) and v and not re.match(r"^https?://", v, re.I):
                issues.append(f'{clip(tcol, 80)}: "{clip(v)}" is not a web link')
            o[tcol] = v
        for c in required:
            if not o.get(c):
                issues.append(f"{clip(c, 80)}: missing")
        if sku_col and o.get(sku_col):
            if o[sku_col] in seen:
                issues.append(f"{clip(sku_col, 80)}: {clip(o[sku_col])} already on row {seen[o[sku_col]]}")
            else:
                seen[o[sku_col]] = r["\x00row"]
        for fixed_col, fixed_val in m.get("fixed", {}).items():
            if fixed_col in o and not o[fixed_col]:
                o[fixed_col] = fixed_val
        o["\x00row"] = r["\x00row"]
        (review if issues else out).append(o)
        if issues:
            review[-1]["\x00issues"] = "; ".join(issues)  # internal key: a template column may be named "issues"
    os.makedirs(a.out, exist_ok=True)
    for name in ("import_ready.csv", "needs_review.csv", "summary.md"):
        refuse_overwrite(os.path.join(a.out, name), [a.supplier, a.template])
    write_csv(os.path.join(a.out, "import_ready.csv"), th, out)
    # positional, so a template column can never collide with the row-number or issues columns
    with _open_out(os.path.join(a.out, "needs_review.csv")) as f:
        w = csv.writer(f)
        w.writerow([safe_cell(v) if SAFE_CELLS else v for v in ["_row"] + th + ["issues"]])
        for o in review:
            w.writerow([safe_cell(v) if SAFE_CELLS else v for v in [o[ROW]] + [o.get(c, "") for c in th] + [o.get("\x00issues", "")]])
    msg = (f"Supplier rows: {len(rows)}. Ready: {len(out)}. Need your decision: {len(review)}.\n"
           "Check import_ready.csv against the template you downloaded from the store before uploading. Nothing was uploaded.")
    with _open_out(os.path.join(a.out, "summary.md"), encoding="utf-8") as f:
        f.write("# Catalog check\n\n" + msg + "\n")
    print(msg)
    return out, review


def main(argv=None):
    p = argparse.ArgumentParser(prog="storecheck", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--version", action="version", version=__version__)
    sp = p.add_subparsers(dest="cmd", required=True)
    r = sp.add_parser("recon")
    r.add_argument("--orders", required=True); r.add_argument("--invoices", required=True)
    r.add_argument("--map", required=True); r.add_argument("--out", required=True)
    r.add_argument("--raw", action="store_true", help="do not prefix formula-like cells (default prefixes them with an apostrophe)")
    c = sp.add_parser("catalog")
    c.add_argument("--supplier", required=True); c.add_argument("--template", required=True)
    c.add_argument("--map", required=True); c.add_argument("--out", required=True)
    c.add_argument("--raw", action="store_true", help="do not prefix formula-like cells (default prefixes them with an apostrophe)")
    a = p.parse_args(argv)
    global SAFE_CELLS
    SAFE_CELLS = not a.raw
    try:
        (recon if a.cmd == "recon" else catalog)(a)
    except (KeyError, TypeError, AttributeError, ValueError) as e:
        print(f"error: unexpected problem with the input or map file ({type(e).__name__}: {e})", file=sys.stderr)
        return 2
    except UserError as e:
        print("error:", e, file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
