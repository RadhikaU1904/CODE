# Databricks notebook source
# MAGIC %md
# MAGIC # Power BI PDF vs Databricks dashboard PDF
# MAGIC Reads both PDFs and compares the tables and KPI cards. Charts and maps are not compared.
# MAGIC It only reads the two PDF files. It does not touch any data.

# COMMAND ----------
# MAGIC %pip install pdfplumber pypdfium2 rapidocr-onnxruntime openpyxl

# COMMAND ----------
# MAGIC %md
# MAGIC ## Step 1: the two PDFs
# MAGIC Download both PDFs at the same time of day, then put their paths here.

# COMMAND ----------
PBI_PDF = "PASTE POWER BI PDF PATH"
DBX_PDF = "PASTE DATABRICKS DASHBOARD PDF PATH"
REPORT = "H&W Weekly Trade Report"
OUT_DIR = "."                     # folder for the Excel, chart and email text ("." = this notebook's folder)
TIMEZONE = "America/Chicago"
SIGN_OFF = "Radhika"              # name under "Thanks," in the email

# COMMAND ----------
# MAGIC %md
# MAGIC ## Step 2: report settings
# MAGIC Which tables to compare, on which page of each PDF, and the row names. For another report, only this cell changes.

# COMMAND ----------
import re, difflib
from collections import Counter
import pandas as pd

# ---------------- CONFIG: the only part that changes for another report ----------------
BU_DBX = ["Total", "A/I", "B", "E", "F", "M", "O"]          # column order in the Databricks PDF
BU_PBI = ["Total", "E", "F", "M", "B", "A/I", "O"]          # column order in the Power BI PDF
W6 = ["Actual (Week)", "vs Plan (Week)", "Comp % (Week)", "Actual (MTD)", "vs Plan (MTD)", "Comp % (MTD)"]
L6 = ["Actual (Week)", "vs LY (Week)", "Actual (MTD)", "vs LY (MTD)", "Actual (YTD)", "vs LY (YTD)"]
C5 = ["Merch $", "vs Plan", "vs LY", "Script/Units vs LY", "AUR vs LY"]
C15 = [f"{c} ({p})" for p in ("Week", "MTD", "YTD") for c in C5]
M4 = ["Week", "WoW %", "YTD", "YoY %"]
# Columns that exist only in the Databricks PDF (positions in the Databricks row, counted from 0). Skipped before comparing.
# Applied only when the Databricks row really has those extra numbers, so the old layout still works.
# Columns that exist only in the Databricks dashboard (none since the Dec 9 revert).
# If extra columns are ever added again, tell Venkat first, then fill this in, e.g.
#   "Scorecard": [(8, [1, 5])]   = rows with 8 numbers: skip positions 1 and 5
DBX_ONLY = {}
# Text on the Databricks pages that is not part of any table (titles, filters, chart legends, Executive Read).
# The automatic "extra in Databricks" check ignores these. Add noise here after the first run - never real row names.
EXTRA_IGNORE = ["globalfilters", "walmartweek", "weekshown", "executiveread", "bottomline", "designedby", "hover",
                "glossary", "rxdpenetrationrxs", "comp sales12weeks", "week"]
# (table, Databricks page, Power BI page, kind, columns, value types, rows)   row = "Name|other name@columns present"
TABLES = [
 ("KPI cards", 1, 6, "kpi", None, None, ["H&W Merch Sales", "Vision Merch Sales", "Pharmacy Adj. Scripts", "Rx Delivery GMV", "Rx Delivery Penetration"]),
 ("Scorecard", 1, 6, "plain", ["Comp % (Week)", "Comp % (MTD)", "Comp % (QTD)", "vs Plan (Week)", "vs Plan (MTD)", "vs Plan (QTD)"], None,
  ["H&W Total", "Excl. Rx AUR Deflation@0,1,2", "Pharmacy", "Vision", "Pharmacy Adj.Scripts", "Vision Units@0,1,2"]),
 ("Pharmacy Category (Exec)", 1, 6, "plain", C5, None, ["Total", "Generic", "Brand excl.GLP1", "GLP1"]),
 ("Net Sales", 2, 1, "plain", W6, "$$%$$%", ["Health & Wellness", "Excl. Rx AUR Deflation@0,2,3,5", "Pharmacy", "Vision"]),
 ("Script Sold", 2, 1, "plain", W6, "nn%nn%", ["Pharmacy|Pharmacy (Adj)", "Vision Units|Vision (Units)@0,2,3,5"]),
 ("Traffic", 2, 1, "plain", L6, "n%n%n%", ["Pharmacy", "Vision"]),
 ("Digital Pharmacy", 2, 1, "plain", L6, None, ["New Rx Accounts|Rx Accounts"]),
 ("Rx Delivery (S&V)", 2, 1, "plain", L6, None, ["New RxD Patient", "Rx Delivered Orders", "% RxD Penetration", "GMV Delivered"]),
 ("Pharmacy Category", 3, 2, "plain", C15, None, ["Total", "Generic", "Brand excl.GLP1", "GLP1"]),
 ("Vision Category", 3, 2, "plain", C15, None, ["Merch Total", "Frames", "Lenses", "Contact", "Other", "Warranty"]),
 ("Pharmacy Operations", 3, 2, "plain", ["Actual", "vs Plan", "vs LY", "vs LW"], None, ["Immunizations", "Central Fill Scripts", "Store Wage per Script (PPE)"]),
 ("Vision Operations", 3, 2, "plain", ["Actual", "vs LY", "vs LW"], None, ["AOD Exams", "Exam Conversions", "Warranty Conversion %"]),
 ("Geography Scorecard", 4, 3, "geo", ["Actual", "vs LY"], None,
  ["Rx Merch Sales ($)", "Rx Adj Scripts Sold|Rx Scripts (Adj)", "Rx Visits", "Rx NPS", "% RxD Penetration", "Vision Merch Sales ($)", "Vision Units", "Vision Visits", "Vision NPS"]),
 ("RxD Metrics", 5, 4, "plain", M4, None, ["RxD Scripts Count", "RxD Scripts per Order", "% RxD Penetration", "GMV Delivered", "Average Basket Size", "New RxD Patient", "Repeat RxD Patient"]),
 ("Rx Delivery Funnel", 5, 4, "plain", M4, None, ["Order Ready Session|Rx Delivery Order Ready Session", "Add to Cart|Rx Delivery Add to Cart", "Placed Orders|Rx Delivery Placed Orders", "Delivered Orders"]),
 ("Rx Delivery by Geography", 5, 4, "geo", ["Total", "WoW %"], None,
  ["Orders Delivered", "Orders Cancelled", "Cold Chain Orders", "RxD Scripts Count", "% RxD Penetration", "% Mixed Basket|% Mixed Basket (Delivered)", "Perfect Order Rate"]),
]
HEADER_WORDS = {"week", "mtd", "qtd", "ytd", "actual", "total", "wow", "yoy", "vsly", "vsplan", "vslw", "comp", "compvsly"}   # column headers that can land on the same line as a row
IGNORE_TEXT = ("beingvalidated", "previousstage")       # words inside a Databricks row that are not a row name
LOW_CONF = 0.90                                          # below this, a difference is "Check manually", not "No match"
CHECK = "Check manually"
SKIP = "Not compared"                                   # a report marks the number as not final (reason in the Note / Reason column)
# Words that mean "this number is not final". Lines with these words are listed in the email (both reports).
# Only a Power BI "Pending Validation" box stops a number from being compared; Databricks notes are listed but compared.
# v17: any of these on a report means "this number is not final". On Power BI, a row covered by one of them is
# not compared. On Databricks, a row is not compared when the note sits on the row and its numbers could not be read.
SKIP_PHRASES = ["pending validation", "pending review", "awaiting validation", "being validated", "under validation",
                "validation in progress", "under review", "not available", "data not available", "no data", "data delayed",
                "data pending", "not yet available", "coming soon", "temporarily unavailable", "under maintenance"]
WARN_WORDS = SKIP_PHRASES + ["preliminary", "incomplete", "partial data", "error"] + ["pending validation", "being validated", "under review", "not available", "no data", "data delayed",
              "preliminary", "incomplete", "partial data", "error"]


# COMMAND ----------
# MAGIC %md
# MAGIC ## Step 3: reading and comparing rules
# MAGIC This cell only defines the rules. Nothing runs yet.

# COMMAND ----------
# ---------------- small tools ----------------
VAL = r"(?:-?\$?\d[\d,]*\.?\d*[KMB%]?(?:\s(?:Δ|pts))?|NA)"
ROW = re.compile(rf"((?:(?<!\d)% )?[A-Za-z][A-Za-z0-9 .&()/*%$-]*?)\s+((?:{VAL}(?:\s+|$)){{2,}})$")
VALO = re.compile(r"-?\$?\d[\d,]*\.?\d*[KMB%]?|NA")
GLUED = re.compile(r"^(.*[A-Za-z)%])((?:-\$?|\$)\d[\d,]*\.?\d*[KMB%]?|\d[\d,]*\.\d+[KMB%]?)$")
def raw(s):    return re.sub(r"[^a-z0-9]", "", str(s).lower())
def clean(v):  return re.sub(r"\s+", " ", str(v or "")).strip()
def num(v):    return re.sub(r"[^0-9.$%KMB-]", "", str(v))
def digits(v): return "".join(ch for ch in str(v) if ch in "0123456789.-")
def type_ok(vals, types):
    if not types: return True
    for v, t in zip(vals, types):
        if v in ("NA", "?"): continue
        if t == "$" and "$" not in v: return False
        if t == "%" and not v.endswith("%"): return False
        if t == "n" and ("$" in v or v.endswith("%")): return False
    return True
def spec(row):
    names, _, cols = row.partition("@")
    return names.split("|"), ([int(c) for c in cols.split(",")] if cols else None)

# ---------------- Power BI PDF (text) ----------------
def unshuffle(s):
    if len(s) < 6 or len(s) % 2 or any(c % 2 for c in Counter(s).values()): return None
    def go(i, pend, t):
        if i == len(s): return t if not pend else None
        if pend and pend[0] == s[i]:
            r = go(i + 1, pend[1:], t)
            if r is not None: return r
        return go(i + 1, pend + s[i], t + s[i]) if len(t) < len(s) // 2 else None
    return go(0, "", "")
def preclean(line):
    toks = [(unshuffle(t) or t) if any(c.isdigit() for c in t) else t for t in line.split(" ")]
    line = re.sub(r"(\d\.)\s+(\d)", r"\1\2", " ".join(toks))
    return re.sub(r"(\d) %(?=\s+[-$\d]|\s*$)", r"\1%", line)
def pbi_rows_from_text(pages):
    out, only_vals = [], re.compile(rf"(?:{VAL}\s*)+")
    for p, text in enumerate(pages, 1):
        names = []
        for n, line in enumerate((text or "").splitlines()):
            line = preclean(line).strip()
            if only_vals.fullmatch(line):
                vals = [clean(v) for v in re.findall(VAL, line)]
                owner = next((x for x in reversed(names) if n - x[0] <= 3 and not x[2]), None)
                if len(vals) >= 3 and owner:
                    owner[2] = True
                    out.append({"page": p, "name": owner[1], "key": raw(owner[1]), "vals": vals})
                elif len(vals) >= 3:
                    out.append({"page": p, "name": "", "key": "", "vals": vals})
                continue
            m = ROW.search(line)
            if m:
                out.append({"page": p, "name": m.group(1).strip(), "key": raw(m.group(1)), "vals": [clean(v) for v in re.findall(VAL, m.group(2))]})
                names.append([n, m.group(1).strip(), False])
            elif line and len(line) <= 40 and not re.search(r"\d", line):
                names.append([n, line, False])
    merged, i = [], 0
    while i < len(out):
        r, nx = out[i], out[i + 1] if i + 1 < len(out) else None
        if nx and r["key"] and nx["page"] == r["page"] and nx["key"] == r["key"] and len(r["vals"]) <= 2 and len(nx["vals"]) >= 6:
            merged.append({**r, "vals": r["vals"] + nx["vals"]}); i += 2
        else:
            merged.append(r); i += 1
    return merged
def subseq(a, b):
    it = iter(b); return all(ch in it for ch in a)
def pbi_kind(k, names):
    cs = [raw(n) for n in names]
    if k in cs: return "exact"
    for c in cs:
        if sorted(k) == sorted(c * 2): return "doubled"
        if k.startswith(c) and any(ch.isdigit() for ch in k[len(c):]): return "jumble"
        if len(c) >= 8 and k.endswith(c): return "suffix"
        if len(c) < len(k) <= 2 * len(c) and k[:3] == c[:3] and k[-5:] == c[-5:] and subseq(c, k): return "fuzzy"
    return None
def pbi_kpis(pages, page):
    lines = (pages[page - 1] or "").splitlines()
    start = next((i for i, l in enumerate(lines) if "MERCH SALES" in l and l.upper() == l), None)
    if start is None: return []
    cards = [{"Actual": clean(a)} for a in re.findall(VAL, lines[start + 1])]
    for l in lines[start + 2:start + 8]:
        pairs = re.findall(rf"({VAL})\s+vs\s+(LY|Plan|LW)", l)
        if pairs:
            for k, (v, lab) in enumerate(pairs):
                if k // 2 < len(cards): cards[k // 2]["vs " + lab] = clean(v)
            break
        one = re.findall(VAL, l)
        if len(one) == 1 and cards: cards[0]["Excl. Rx AUR Deflation"] = clean(one[0])
    return cards

# ---------------- Databricks PDF (read as a picture, OCR) ----------------
SYM = "▲▼↑↓△Δ"
UNITV = r"-?\$?\d[\d,]*\.?\d*[KMB%]"
def _multi(tok):
    """one word -> list of values inside it ('-0.7%0.5%' -> two values), or None if it is not only values"""
    s = tok.replace("−", "-").replace("–", "-").strip(SYM)
    if not s: return []
    out = []
    for part in re.split(r"(?<=[\dKMB%])(?=[-$])", s):
        if VALO.fullmatch(part): out.append(part)
        elif re.fullmatch(rf"(?:{UNITV})+(?:-?\$?\d[\d,]*\.?\d*)?", part):
            out += re.findall(rf"{UNITV}|-?\$?\d[\d,]*\.?\d*$", part)
        else: return None
    return [v for v in out if v]
def fix_o(t):
    """the picture-reader sometimes reads a zero as the letter o: '$o' is '$0', '1o.5%' is '10.5%'"""
    t = re.sub(r"(?<![A-Za-z0-9])(-?\$)[oO](?=[\d.,KMB%]*(?:\s|$))", r"\g<1>0", t)
    t = re.sub(r"(?<![A-Za-z0-9])(-?)[S§](?=\d[\d.,]*[KMB](?:\s|$))", r"\g<1>$", t)   # '-S2.9M' is '-$2.9M'
    return re.sub(r"(?<=\d)[oO](?=[\d.,%])|(?<=[\d.,])[oO](?=\d)", "0", t)
def split_piece(t):
    """one piece of text read from the picture -> [('val', x) / ('name', x), ...] in reading order"""
    toks = fix_o(t).split()
    a, pre = 0, []
    while a < len(toks) and _multi(toks[a]) is not None: pre += _multi(toks[a]); a += 1
    b, suf = len(toks), []
    while b > a and _multi(toks[b - 1]) is not None: suf = _multi(toks[b - 1]) + suf; b -= 1
    name = " ".join(toks[a:b])
    while name and suf and re.fullmatch(r"\d{1,2}", suf[0]): name += suf.pop(0)        # 'GLP 1' stays a name
    g = GLUED.match(name.replace(" ", "").replace("−", "-").replace("–", "-")) if name else None
    if g and _multi(g.group(2)): name, suf = g.group(1), _multi(g.group(2)) + suf
    return [("val", v) for v in pre] + ([("name", name)] if name else []) + [("val", v) for v in suf]
def ocr_value(t):
    p = split_piece(t)
    return p[0][1] if len(p) == 1 and p[0][0] == "val" else None
ROT = {"W": "M", "M": "W", "6": "9", "9": "6", "S": "5", "5": "S", "'": ".", ":": ".", "*": ".", ".": ".", ",": ",",
       "0": "0", "8": "8", "1": "1", "$": "$", "%": "%", "-": "-", "K": "K", "B": "B"}
def unflip(x):
    """the picture-reader sometimes reads a number upside down: "W6'6$" is really "$9.9M". Turn it back."""
    s = "".join(ROT.get(ch, "#") for ch in reversed(x.replace(" ", "")))
    return s if "#" not in s and any(c.isdigit() for c in s) and VALO.fullmatch(s) else None
def pieces(t, s):
    """one piece of text -> [(kind, text, confidence)], with upside-down numbers fixed and unreadable ones marked '?'"""
    out = []
    for kind, x in split_piece(t):
        if kind == "name":
            u = unflip(x)
            if u: out.append(("val", u, min(s, 0.89))); continue
            if sum(c.isalpha() for c in x) < 3 and any(c.isdigit() for c in x): out.append(("val", "?", 0.0)); continue
        out.append((kind, x, s))
    return out
_KNOWN = None
def is_row_name(t):
    """True only if this text is one of the row names listed in TABLES (so headers like 'Week' never split a line)."""
    global _KNOWN
    if _KNOWN is None:
        _KNOWN = {raw(n) for tb in TABLES for row in (tb[6] or []) for n in spec(row)[0]}
    k = raw(t)
    return bool(k) and (k in _KNOWN or any(difflib.SequenceMatcher(None, k, c).ratio() >= 0.88 for c in _KNOWN))

def ocr_lines(result, gap=25):
    """OCR result of one page -> lines of (text, confidence), top to bottom, left to right.
    If two table rows sit so close that they come out as one line, the line is split again:
    each row name at the left keeps the pieces that are nearest to its own height."""
    items = sorted((sum(p[1] for p in b) / 4, sum(p[0] for p in b) / 4, t, float(s)) for b, t, s in (result or []))
    lines, cur, last = [], [], None
    for y, x, t, s in items:
        if last is not None and y - last > gap:
            lines.append(cur); cur = []
        cur.append((x, y, t, s)); last = y
    if cur: lines.append(cur)
    out = []
    for ln in lines:
        nums = [x for x, y, t, s in ln if re.search(r"\d", t)]
        left = min(nums) if nums else None
        names = sorted({round(y) for x, y, t, s in ln
                        if left is not None and x < left and is_row_name(t)})   # only real table row names, never headers or labels
        rows = []
        for y in names:                                   # row names that are clearly at different heights
            if not rows or y - rows[-1] > gap * 0.4: rows.append(y)
        if len(rows) < 2:
            out.append([(t, s) for x, y, t, s in sorted(ln)]); continue
        parts = {r: [] for r in rows}
        for x, y, t, s in ln: parts[min(rows, key=lambda r: abs(r - y))].append((x, t, s))
        for r in rows: out.append([(t, s) for x, t, s in sorted(parts[r])])
    return out
SHIFTED_ROWS = []   # v18.1: Databricks rows whose numbers were found on the line under the row name
def dbx_rows_from_lines(pages_lines):
    """v18.1 backup step: sometimes a row name (e.g. "Order Ready Session") sits alone on its line and its numbers land on the
    next line together with the column headers ("Total  WoW%  Total  YoY%  384.8K ..."). Only in that case are the numbers given
    to the row name above. A normal line (name and numbers together) is read exactly as before."""
    out = []
    for p, lines in enumerate(pages_lines, 1):
        pending = None
        for ln in lines:
            toks = [tk for t, s in ln for tk in pieces(t, s)]
            has_val = any(k == "val" for k, x, cf in toks)
            if pending is not None and has_val:
                i = 0
                while i < len(toks) and toks[i][0] != "val": i += 1
                lead = [raw(x) for k, x, cf in toks[:i] if raw(x)]
                # only headers before the numbers, and at least one real header (not just "Total", which can be a real row)
                if lead and all(k in HEADER_WORDS for k in lead) and any(k != "total" for k in lead):
                    toks = [("name", pending, 1.0)] + toks[i:]
                    SHIFTED_ROWS.append((p, pending))
            if has_val:
                pending = None
            else:
                real = [x for k, x, cf in toks if raw(x) and raw(x) not in HEADER_WORDS
                        and not any(w in raw(x) for w in IGNORE_TEXT)]
                pending = real[0] if len(real) == 1 and is_row_name(real[0]) else None
            cur = None
            for kind, x, cf in toks:
                if True:
                    if kind == "val":
                        if cur: cur["vals"].append(x); cur["conf"].append(cf)
                        continue
                    k = raw(x)
                    if not k or any(w in k for w in IGNORE_TEXT): continue
                    if cur is not None and k in HEADER_WORDS: continue          # a column header sitting inside a row
                    cur = {"page": p, "name": x, "key": k, "vals": [], "conf": []}; out.append(cur)
    return [r for r in out if r["vals"]]
def dbx_kpis(lines):
    start = next((i for i, ln in enumerate(lines) if any(raw(t) == "hwmerchsales" for t, s in ln)), None)
    if start is None: return None
    vl = [[(x, cf) for t, s in ln for kind, x, cf in pieces(t, s) if kind == "val"] for ln in lines[start + 1:start + 7]]
    a = next((v for v in vl if len(v) >= 5), None)
    b = next((v for v in vl if len(v) >= 10 and v is not a), None)
    if not a or not b or len(a) != 6: return None
    act, b = [a[0], a[2], a[3], a[4], a[5]], b[-10:]
    cards = []
    for i in range(5):
        c = {"Actual": act[i], ("vs LY"): b[2 * i], ("vs Plan" if i < 3 else "vs LW"): b[2 * i + 1]}
        if i == 0: c["Excl. Rx AUR Deflation"] = a[1]
        cards.append(c)
    return cards

# ---------------- compare ----------------
def verdict(d, p, conf=1.0):
    if d == "?": return CHECK, "This Databricks number could not be read from the picture."
    if num(d) == num(p): return ("Match – style only" if p.endswith("pts") else "Match"), ""
    if conf < LOW_CONF: return CHECK, f"Databricks value was read from the picture with low confidence ({conf:.2f})."
    return "No match", ""
def vkind(v): return "%" if str(v).endswith("%") else "$" if "$" in str(v) else "n"
def place_blanks(short, full):
    """A Power BI row with one or two empty cells has fewer numbers than columns. Work out where the empty cells are:
       try every place for them and keep the one where the most numbers agree with the Databricks row, then the most
       number types agree (%, $, plain). Returns (row with "" in the empty cells, positions the code is not sure about)."""
    from itertools import combinations
    n, k = len(full), len(full) - len(short)
    tries = []
    for gaps in combinations(range(n), k):
        it = iter(short); row = ["" if i in gaps else next(it) for i in range(n)]
        same = sum(num(a) == num(b) for a, b in zip(row, full) if a)
        kinds = sum(vkind(a) == vkind(b) for a, b in zip(row, full) if a)
        tries.append(((same, kinds), row))
    tries.sort(key=lambda t: t[0], reverse=True)
    top = [row for sc, row in tries if sc == tries[0][0]]
    unsure = {i for i in range(n) if len({r[i] for r in top}) > 1}
    return top[0], unsure

def dbx_name_ok(k, names):
    cs = [raw(n) for n in names]
    if k in cs: return 2
    return 1 if any(difflib.SequenceMatcher(None, k, c).ratio() >= 0.88 for c in cs) else 0

LAYOUT_NOTES = set()   # filled while comparing: tables where the Databricks layout differs from Power BI

def drop_dbx_only(rows, table, n):
    """Return the Databricks rows with Databricks-only columns removed (only rows that have more numbers than Power BI)."""
    layouts = DBX_ONLY.get(table)
    if not layouts: return rows
    out = []
    for r in rows:
        L = len(r["vals"])
        if L > n:
            best = min(layouts, key=lambda t: (abs(t[0] - L), -t[0]))
            if abs(best[0] - L) > 1:
                # extra numbers that do not fit a known extra-column layout are chart labels or text on the same line:
                # keep the row as it is (the first numbers are the table), skip nothing
                out.append(r); continue
            LAYOUT_NOTES.add(f"{table}: Databricks rows have extra columns ({L} numbers, Power BI has {n}) - same as the Dec 8/9 layout")
            skip = best[1]
            k = [i for i in skip if i < L]
            keep = [i for i in range(L) if i not in k]
            vals, conf = [r["vals"][i] for i in keep], [r["conf"][i] for i in keep]
            if len(vals) < n:                              # this read missed a number: leave the gap empty so the other read fills it
                vals += [""] * (n - len(vals)); conf += [0.0] * (n - len(conf))
            r = dict(r, vals=vals, conf=conf)
        out.append(r)
    return out

def compare(dbx_rows, dbx_page1_lines, pbi_rows, pbi_pages):
    all_dbx_rows = dbx_rows
    res, used_d, used_p = [], set(), set()
    def emit(t, r, c, d, p, st, note=""): res.append({"table": t, "row": r, "column": c, "Databricks": d, "Power BI": p, "Match?": st, "Note": note})
    for table, dp, pp, kind, cols, types, rows in TABLES:
        if kind == "kpi":
            dc, pc = dbx_kpis(dbx_page1_lines), pbi_kpis(pbi_pages, pp)
            for i, r in enumerate(rows):
                fields = ["Actual"] + (["Excl. Rx AUR Deflation"] if i == 0 else []) + ["vs LY", "vs Plan" if i < 3 else "vs LW"]
                for f in fields:
                    d = dc[i].get(f) if dc else None; p = pc[i].get(f) if i < len(pc) else None
                    if not d or not p: emit(table, r, f, d[0] if d else "", p or "", CHECK, "KPI card could not be read on one side.")
                    else: emit(table, r, f, d[0], p, *verdict(d[0], p, d[1]))
            continue
        for row in rows:
            names, present = spec(row); label = names[0]
            if kind == "plain":
                idx = present or list(range(len(cols))); n = len(idx); ty = [types[i] for i in idx] if types else None
                dbx_rows = drop_dbx_only(all_dbx_rows, table, n)
                dc = [(-dbx_name_ok(r["key"], names), len(r["vals"]), j) for j, r in enumerate(dbx_rows) if j not in used_d and r["page"] == dp
                      and dbx_name_ok(r["key"], names) and len(r["vals"]) >= n and type_ok(r["vals"][:n], ty)]
                d = dbx_rows[min(dc)[2]] if dc else None
                best = None
                for j, r in enumerate(pbi_rows):
                    if j in used_p or r["page"] != pp or not pbi_kind(r["key"], names): continue
                    pv = [v for v in r["vals"] if v != "NA"] if present else r["vals"]
                    if len(pv) < n or not type_ok(pv[:n], ty): continue
                    sc = sum(num(a) == num(b) for a, b in zip(d["vals"], pv[:n])) if d else 0
                    ex = 1 if pbi_kind(r["key"], names) == "exact" else 0      # the exact row name beats a chart legend that ends with it
                    if best is None or (sc, ex, -len(pv)) > best[0]: best = ((sc, ex, -len(pv)), j, pv[:n])
                found_by_values = False
                if d is None and best is not None:
                    cand = [(sum(num(a) == num(b) for a, b in zip(r["vals"][:n], best[2])), j) for j, r in enumerate(dbx_rows)
                            if j not in used_d and r["page"] == dp and len(r["vals"]) >= n]
                    if cand and max(cand)[0] >= max(3, -(-n * 6 // 10)):
                        dc = [(0, 0, max(cand)[1])]; d = dbx_rows[dc[0][2]]; found_by_values = "Databricks"
                if d and (best is None or (best[0][0] == 0 and n >= 3)):   # nothing found, or the row found by name agrees on no number at all
                    for j, r in enumerate(pbi_rows):
                        if j in used_p or r["page"] != pp: continue
                        pv = [v for v in r["vals"] if v != "NA"] if present else r["vals"]
                        for o in range(len(pv) - n + 1):
                            sc = sum(num(a) == num(b) for a, b in zip(d["vals"], pv[o:o + n]))
                            if sc >= max(3, -(-n * 6 // 10)) and (best is None or sc > best[0][0]): best = ((sc, 0), j, pv[o:o + n]); found_by_values = True
                if d and best is None and n >= 3:
                    # v17.6: on a day when this row really differs, fewer numbers agree (Dec 16 Placed Orders: 2 of 4). Accept a line with
                    # the same kinds of numbers (K / % / M / %) and at least 2 agreeing, but only if exactly one such line is on the page.
                    kinds = [vkind(v) for v in d["vals"][:n]]
                    loose = []
                    for j, r in enumerate(pbi_rows):
                        if j in used_p or r["page"] != pp or r["key"]: continue
                        pv = [v for v in r["vals"] if v != "NA"] if present else r["vals"]
                        for o in range(len(pv) - n + 1):
                            w = pv[o:o + n]
                            sc = sum(num(a_) == num(b_) for a_, b_ in zip(d["vals"], w))
                            if sc >= 2 and [vkind(v) for v in w] == kinds: loose.append((sc, j, w))
                    top = [x for x in loose if x[0] == max((y[0] for y in loose), default=0)]
                    if len(top) == 1:
                        best = ((top[0][0], 0), top[0][1], top[0][2]); found_by_values = True
                # v16: a Power BI "row" that agrees on no number and is either much longer than the table row or only a
                # partial name match is chart labels (Dec 14: Delivered Orders read 574.2K / 571.8K from the chart) -> Check manually
                gap_note = ""
                chart_like = bool(d and best and not found_by_values and best[0][0] == 0 and n >= 3)   # not one number agrees: wrong line
                if chart_like:
                    # v16.8: the row name often sits next to the chart labels and the real table numbers are on the next line
                    # with no name (Rx Delivery funnel, Delivered Orders). Pick the nearest unnamed line after it whose number
                    # kinds (K / % / M) are the same as the Databricks row and that agrees on at least one number.
                    near = [(abs(j - best[1]), j, r["vals"][:n]) for j, r in enumerate(pbi_rows)
                            if j not in used_p and j != best[1] and r["page"] == pp and not r["key"] and len(r["vals"]) >= n
                            and [vkind(v) for v in r["vals"][:n]] == [vkind(v) for v in d["vals"][:n]]
                            and sum(num(a) == num(b) for a, b in zip(d["vals"], r["vals"][:n])) >= 1 and abs(j - best[1]) <= 3]
                    if near:
                        _, j2, pv2 = min(near); best = ((0, 0), j2, pv2); chart_like = False
                        gap_note = "Power BI row name sits next to a chart; the table numbers were found on the next line."
                unsure = set()
                if d and best is None:                     # a Power BI row with one or two empty cells: same name, fewer numbers
                    for j, r in enumerate(pbi_rows):
                        if j in used_p or r["page"] != pp or not pbi_kind(r["key"], names): continue
                        pv = [v for v in r["vals"] if v != "NA"] if present else r["vals"]
                        if n - 2 <= len(pv) < n and n >= 3:
                            row_p, unsure = place_blanks(pv, d["vals"][:n])
                            best = ((0, 0), j, row_p)
                            gap_note = "Power BI shows an empty cell in this row; its place was worked out from the other cells."
                            break
                if d: used_d.add(min(dc)[2])
                if best: used_p.add(best[1])
                for q, ci in enumerate(idx):
                    dv, pv = (d["vals"][q] if d else ""), (best[2][q] if best else "")
                    if chart_like:
                        emit(table, label, cols[ci], dv, pv, CHECK, "The Power BI numbers found for this row look like chart labels, not the table. Check by eye."); continue
                    if d and best and q in unsure:
                        emit(table, label, cols[ci], dv, pv, CHECK, "Power BI row has an empty cell and its place is not certain."); continue
                    if d and best and gap_note and pv == "":
                        emit(table, label, cols[ci], dv, "(blank)", "Match" if dv in ("", "NA") else "No match", "Power BI shows this cell empty."); continue
                    if d and best:
                        st, note = verdict(dv, pv, d["conf"][q])
                        emit(table, label, cols[ci], dv, pv, st, note or (gap_note if st != "Match" else "") or ((f"Row name is unreadable in the {found_by_values if isinstance(found_by_values, str) else 'Power BI'} PDF; row found by its values." if found_by_values else "")))
                    else: emit(table, label, cols[ci], dv, pv, CHECK, "Row not readable in the " + ("Databricks" if not d else "Power BI") + " PDF.")
            else:   # geo: 7 business units x 2 columns, different order in the two reports
                dbx_rows = all_dbx_rows
                dc = [(-dbx_name_ok(r["key"], names), j) for j, r in enumerate(dbx_rows) if j not in used_d and r["page"] == dp and dbx_name_ok(r["key"], names) and len(r["vals"]) >= 14]
                d = dbx_rows[min(dc)[1]] if dc else None
                pc = [(j, r) for j, r in enumerate(pbi_rows) if j not in used_p and r["page"] == pp and pbi_kind(r["key"], names) and len(r["vals"]) >= 12]
                def geo_score(r):
                    if not d: return 0
                    mm = max(0, 14 - len(r["vals"]))
                    return sum(num(d["vals"][BU_DBX.index(BU_PBI[q // 2]) * 2 + q % 2]) == num(r["vals"][q - mm]) for q in range(mm, 14))
                pj, p = max(pc, key=lambda x: geo_score(x[1])) if pc else (None, None)
                if d: used_d.add(min(dc)[1])
                if p: used_p.add(pj)
                m = max(0, 14 - len(p["vals"])) if p else 0          # Total cells sitting on top of the row name in the Power BI PDF
                for q in range(14):
                    bu, col = BU_PBI[q // 2], cols[q % 2]
                    di = BU_DBX.index(bu) * 2 + q % 2
                    dv = d["vals"][di] if d else ""
                    cname = f"{bu} · {col}"
                    if not d or not p: emit(table, label, cname, dv, "", CHECK, "Row not readable in the " + ("Databricks" if not d else "Power BI") + " PDF."); continue
                    if q < m:
                        want = "".join(digits(d["vals"][BU_DBX.index("Total") * 2 + z]) for z in range(m)).replace("-", "")
                        ok = digits(p["name"]).replace("-", "") == want
                        emit(table, label, cname, dv, digits(dv) if ok else digits(p["name"]), "Match" if ok else CHECK, "Total sits on top of the row name in the Power BI PDF; compared on digits only.")
                    else:
                        pv = p["vals"][q - m]; emit(table, label, cname, dv, pv, *verdict(dv, pv, d["conf"][di]))
    return pd.DataFrame(res)

print("Rules are ready. (version 18.1: funnel read by position, Databricks row numbers found on the next line, any 'not final' label label on either report, reasons from the report text)")

# COMMAND ----------
# MAGIC %md
# MAGIC ## Step 4: read the Power BI PDF (as text)

# COMMAND ----------
import pdfplumber
with pdfplumber.open(PBI_PDF) as pdf:
    pbi_pages = [(p.dedupe_chars().extract_text() or "") for p in pdf.pages]
pbi_rows = pbi_rows_from_text(pbi_pages)
print("Power BI pages:", len(pbi_pages), "| table rows read:", len(pbi_rows))

# ---- v16: "Pending Validation" boxes in Power BI ----
# The box hides the numbers on screen, but the numbers are still in the PDF text (checked Dec 14), so without this
# they would be compared as normal numbers. Every row inside the box is marked "Not compared" instead.
def find_pending(path):
    """v17: find any phrase from SKIP_PHRASES drawn on a Power BI page, with the rows under it.
    Returns one entry per label: page, the exact text found, 'box' or 'line', and the rows (name, numbers) it covers."""
    found = []
    with pdfplumber.open(path) as pdf:
        for pno, page in enumerate(pdf.pages, 1):
            # split words by colour: a black label drawn on top of hidden (red/grey) numbers otherwise mixes into one word
            words = page.extract_words(extra_attrs=["non_stroking_color"])
            seen = []
            for phrase in SKIP_PHRASES:
                parts = phrase.split()
                for w in words:
                    # the first word may have a hidden number stuck in front of it ("-95.5%Pending")
                    if not re.sub(r"[^a-z]", "", w["text"].lower()).endswith(parts[0]): continue
                    chain, last = [w], w
                    for p in parts[1:]:          # the next words: to the right on the same line (hidden numbers may sit between)
                        nxt = [x for x in words if re.sub(r"[^a-z]", "", x["text"].lower()).startswith(p[:6])
                               and abs(x["top"] - last["top"]) <= 3 and 0 <= x["x0"] - last["x1"] <= 30]
                        if not nxt: chain = None; break
                        last = min(nxt, key=lambda x: x["x0"]); chain.append(last)
                    if not chain: continue
                    # the whole label: letters-only words touching it on the same line ("Values currently under review")
                    for side_ in (0, 1):
                        while True:
                            e = chain[0] if side_ == 0 else chain[-1]
                            adj = [x for x in words if x not in chain and abs(x["top"] - e["top"]) <= 3 and re.fullmatch(r"[A-Za-z'-]+[.:]?", x["text"])
                                   and (0 <= e["x0"] - x["x1"] <= 8 if side_ == 0 else 0 <= x["x0"] - e["x1"] <= 8)]
                            if not adj: break
                            chain = ([adj[0]] + chain) if side_ == 0 else (chain + [adj[0]])
                    lx0, lx1 = chain[0]["x0"], chain[-1]["x1"]
                    ltop, lbot = min(c["top"] for c in chain), max(c["bottom"] for c in chain)
                    if any(abs(ltop - t) < 3 and lx0 < x1 and lx1 > x0 for t, x0, x1 in seen): continue   # same label, shorter phrase
                    seen.append((ltop, lx0, lx1))
                    label = " ".join(re.sub(r"^[^A-Za-z]+", "", c["text"]) for c in chain)
                    shapes = [o for o in list(page.rects) + list(page.curves) + list(page.images)
                              if o["x0"] <= lx0 + 1 and o["x1"] >= lx1 - 1 and o["top"] <= ltop + 1 and o["bottom"] >= lbot - 1
                              and (o["x1"] - o["x0"]) > (lx1 - lx0) + 20 and (o["bottom"] - o["top"]) < page.height * 0.5]
                    if shapes:                   # the box drawn over the rows: use its full height
                        box = min(shapes, key=lambda o: (o["x1"] - o["x0"]) * (o["bottom"] - o["top"]))
                        y0, y1, how = box["top"] - 2, box["bottom"] + 2, "box"
                    else:                        # no box: a footnote or a label on one row - only rows on the same line
                        y0, y1, how = ltop - 12, lbot + 12, "line"
                    ids = {id(c) for c in chain}
                    band = [x for x in words if x["top"] >= y0 and x["bottom"] <= y1 and id(x) not in ids]
                    lines = []
                    for x in sorted(band, key=lambda x: (x["top"], x["x0"])):
                        if lines and abs(lines[-1][0] - x["top"]) <= 4: lines[-1][1].append(x["text"])
                        else: lines.append([x["top"], [x["text"]]])
                    out = []
                    for _, toks in lines:
                        toks = [re.sub("(?i)" + parts[0] + "$", "", t) for t in toks]
                        name = " ".join(t for t in toks if re.search(r"[A-Za-z]{2}", t) and not re.search(r"\d", t))
                        vals = {num(t) for t in toks if re.search(r"\d", t)} | {digits(t) for t in toks if re.search(r"\d", t)}
                        if name: out.append((name, vals))
                    found.append({"page": pno, "how": how, "text": label, "side": "Power BI", "lines": out})
    return found
PENDING = [b for b in find_pending(PBI_PDF) if b["lines"]]       # a label with no row under it (a footnote) goes to Notes instead
print("'Not final' labels in Power BI (Pending Validation and similar):", len(PENDING))
for b in PENDING: print(f"   - page {b['page']}: '{b['text']}' ({'whole box' if b['how'] == 'box' else 'same line only'}): " + " / ".join(nm for nm, _ in b["lines"]))

# COMMAND ----------
# MAGIC %md
# MAGIC ## Step 5: read the Databricks PDF as a picture, two times
# MAGIC The numbers in this PDF are pictures. Each page is read at three zoom levels. When the reads disagree, the number that two of them agree on is used.

# COMMAND ----------
import pypdfium2 as pdfium
from rapidocr_onnxruntime import RapidOCR
ocr = RapidOCR()
doc = pdfium.PdfDocument(DBX_PDF)
reads = {}
for scale in (3, 4, 5):          # 3 reads: when two disagree, the third decides
    lines = []
    for i in range(len(doc)):
        img = doc[i].render(scale=scale).to_numpy()
        try: result = ocr(img, use_cls=False)[0]        # do not let it turn text upside down
        except TypeError: result = ocr(img)[0]
        lines.append(ocr_lines(result, gap=25 * scale / 3))
    reads[scale] = lines
    print(f"Read at zoom {scale}: {sum(len(l) for pg in lines for l in pg)} pieces of text on {len(lines)} pages")

# COMMAND ----------
# MAGIC %md
# MAGIC ## Step 6: compare
# MAGIC Both reads are compared with Power BI. If the two reads give a different Databricks number, the cell goes to **Check manually**.

# COMMAND ----------
def merge_reads(r1, r2):
    out = r1.copy()
    for i in range(len(out)):
        a, b = r1.at[i, "Databricks"], r2.at[i, "Databricks"]
        if num(a) != num(b):
            if a in ("", "?") and b not in ("", "?"): out.loc[i] = r2.loc[i]      # only the second read got it
            elif a not in ("", "?") and b not in ("", "?"): out.at[i, "Match?"] = CHECK; out.at[i, "Note"] = f"The two reads of the Databricks PDF disagree ({a} / {b})."
        elif a == b and a not in ("", "?") and r1.at[i, "Match?"] == CHECK and r2.at[i, "Match?"] == CHECK \
                and "low confidence" in str(r1.at[i, "Note"]):
            out.at[i, "Match?"] = "No match"; out.at[i, "Note"] = "Read with low confidence, but both reads of the Databricks PDF agree."
    return out
_r = [compare(dbx_rows_from_lines(reads[s]), reads[s][0], pbi_rows, pbi_pages) for s in (3, 4, 5)]
_sh = sorted(set(SHIFTED_ROWS))
if _sh: print("Databricks rows whose numbers were on the next line (backup step used):", ", ".join(f"page {p}: {n}" for p, n in _sh))
res = merge_reads(_r[0], _r[1])
for i in range(len(res)):
    if res.at[i, "Match?"] != CHECK or "disagree" not in str(res.at[i, "Note"]) or i >= len(_r[2]): continue
    a, b, c, p = _r[0].at[i, "Databricks"], _r[1].at[i, "Databricks"], _r[2].at[i, "Databricks"], res.at[i, "Power BI"]
    win = a if num(a) == num(c) else b if num(b) == num(c) else None          # two of the three reads agree
    how = "two of three reads agree"
    if win is None and p and num(p) in (num(a), num(b), num(c)):              # all three differ: one of them equals Power BI
        win, how = p, "the reads differ; one read equals the Power BI number"
    if win is not None:
        res.at[i, "Databricks"] = win
        res.at[i, "Match?"] = "Match" if num(win) == num(p) else "No match"
        res.at[i, "Note"] = f"Databricks read 3 times ({a} / {b} / {c}): {how}."

import os, datetime as dt
from zoneinfo import ZoneInfo
now = dt.datetime.now(ZoneInfo(TIMEZONE)); TODAY = now.strftime("%Y-%m-%d")
TAB_NAMES = {1: "Executive Summary", 2: "Sales & Volume", 3: "Category & Operations", 4: "Geography", 5: "Rx Delivery"}   # Databricks PDF page -> tab
# ---- v18: Rx Delivery funnel in Power BI, read by POSITION (top to bottom), not by name or by agreeing numbers ----
# The funnel numbers are labels inside shapes whose size follows the data, so they move up/down a little each day.
# The funnel always has the same 4 stages in the same order, so: find the label column, take the number lines
# between "Order Ready Session" and "Delivered Orders", sort them top to bottom and give them out in order.
FUNNEL_TABLE = "Rx Delivery Funnel"
def read_funnel(path):
    NUMW = re.compile(r"^[-+]?\$?\d[\d,.]*[KMB%]?$")
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            words = page.extract_words()
            for s_ in [w for w in words if w["text"].lower() == "session"]:
                line = [w for w in words if abs(w["top"] - s_["top"]) <= 3 and w["x1"] <= s_["x1"] and s_["x0"] - w["x0"] < 350]
                if not any(w["text"].lower() == "ready" for w in line): continue
                lx0 = min(w["x0"] for w in line)
                dl = [w for w in words if w["text"].lower() == "delivered" and abs(w["x0"] - lx0) < 20 and 0 < w["top"] - s_["top"] < 300
                      and any(o["text"].lower().startswith("order") and abs(o["top"] - w["top"]) <= 3 and 0 <= o["x0"] - w["x1"] < 15 for o in words)]
                if not dl: continue
                d_ = min(dl, key=lambda w: w["top"])
                xr = max(w["x1"] for w in line + [d_]) + 5
                nums = sorted([w for w in words if NUMW.match(w["text"]) and w["x0"] > xr and s_["top"] - 15 <= w["top"] <= d_["bottom"] + 15],
                              key=lambda w: w["top"])
                groups = []
                for w in nums:
                    if groups and w["top"] - groups[-1][-1]["top"] <= 6: groups[-1].append(w)
                    else: groups.append([w])
                groups = [[x["text"] for x in sorted(g, key=lambda x: x["x0"])] for g in groups if len(g) >= 3]
                if len(groups) == 4 and all(len(g) == 4 for g in groups): return groups
    return None
FUNNEL = read_funnel(PBI_PDF)
_frows = [spec(r)[0][0] for t in TABLES if t[0] == FUNNEL_TABLE for r in t[6]]
if FUNNEL:
    for i in res.index[res["table"] == FUNNEL_TABLE]:
        r = res.loc[i]
        if r["row"] not in _frows or r["column"] not in M4: continue
        p = FUNNEL[_frows.index(r["row"])][M4.index(r["column"])]; d = str(r["Databricks"])
        st, note = (verdict(d, p) if d not in ("", "?") else (CHECK, "This Databricks number could not be read."))
        res.at[i, "Power BI"] = p; res.at[i, "Match?"] = st; res.at[i, "Note"] = note or "Power BI funnel read by position (top to bottom)."
    print("Power BI funnel read by position:", " | ".join(f"{n}: {' / '.join(v)}" for n, v in zip(_frows, FUNNEL)))
else:
    print("Power BI funnel could not be read by position - kept the normal reading.")
res["tab"] = res["table"].map({t[0]: TAB_NAMES[t[1]] for t in TABLES})

# ---- v16: rows under a Power BI "Pending Validation" box are not compared (the pair is skipped on both sides) ----
PBI_PAGE = {t[0]: t[2] for t in TABLES}
res["Reason"] = ""
PBI_TAB = {t[2]: TAB_NAMES[t[1]] for t in TABLES}                # Power BI page -> tab name
_ROWNAMES = {}                                                   # Power BI page -> all row names compared on that page
for _r in res.to_dict("records"): _ROWNAMES.setdefault(PBI_PAGE.get(_r["table"]), set()).add(raw(_r["row"]))
def _best_row(kn, page):
    # v17.3: the row name that fits this box line best. A shorter name inside it ("Warranty" inside
    # "Warranty Conversion %", Dec 15) loses to the full name, so a row next to the box is not skipped by mistake.
    cands = [c for c in _ROWNAMES.get(page, ()) if c and (c == kn or (len(c) >= 5 and c in kn) or (len(kn) >= 5 and kn in c))]
    return max(cands, key=lambda c: (c == kn, len(c) if c in kn else -len(c)), default=None)
def pending_hit(r):
    k, p = raw(r["row"]), str(r["Power BI"])
    for b in PENDING:
        if b["page"] != PBI_PAGE.get(r["table"]): continue
        for name, vals in b["lines"]:
            kn = raw(name)
            if _best_row(kn, b["page"]) != k: continue
            if p in ("", "(blank)") or num(p) in vals or digits(p) in vals: return b
    return None
for i, r in res.iterrows():
    b = pending_hit(r)
    if b:
        res.at[i, "Match?"] = SKIP; res.at[i, "Reason"] = f"'{b['text']}' shown in Power BI"
        res.at[i, "Note"] = f"Power BI shows '{b['text']}' over this row (Power BI page {b['page']}). The number was not compared."
# v17: Databricks side. The page is a picture, so only the words are known, not the box. A row is not compared when
# its Databricks numbers could not be read AND a "not final" phrase is on the same line as the row name, or right next to it.
DBX_PAGE = {t[0]: t[1] for t in TABLES}
DBX_FLAGS = []
for pg, lines in enumerate(reads[3], 1):
    txt = [" ".join(x for x, _ in ln) for ln in lines]
    for li, t in enumerate(txt):
        hit = next((p for p in SKIP_PHRASES if raw(p) in raw(t)), None)
        if hit: DBX_FLAGS.append({"page": pg, "line": li, "text": hit, "near": raw(" ".join(txt[max(0, li - 1):li + 2]))})
for i, r in res.iterrows():
    if r["Match?"] != CHECK or str(r["Databricks"]) not in ("", "?"): continue
    k = raw(r["row"])
    f = next((f for f in DBX_FLAGS if f["page"] == DBX_PAGE.get(r["table"]) and k and k in f["near"]), None)
    if f:
        res.at[i, "Match?"] = SKIP; res.at[i, "Reason"] = f"'{f['text']}' shown in Databricks"
        res.at[i, "Note"] = f"The Databricks dashboard shows '{f['text']}' on this row and no number could be read. Not compared."
n_skip = int((res["Match?"] == SKIP).sum())
print("Not compared (a report says the number is not final):", n_skip)
for why, g in res[res["Match?"] == SKIP].groupby("Reason"): print(f"   - {why}: {len(g)}")

# ---- v16: notes on either report that say a number is not final ----
def note_hits(pages_lines):
    out = []
    for pg, lines in pages_lines:
        for t in lines:
            low = re.sub(r"\s+", " ", t.lower())
            if any(raw(w) in raw(low) for w in WARN_WORDS) and (pg, t.strip()[:140]) not in out: out.append((pg, t.strip()[:140]))
    return out
_lab = {raw(b["text"]) for b in PENDING}
NOTES_PBI = [(pg, t) for pg, t in note_hits([(p, (txt or "").splitlines()) for p, txt in enumerate(pbi_pages, 1)]) if not any(l in raw(t) for l in _lab)]
NOTES_DBX = note_hits([(p, [" ".join(x for x, _ in ln) for ln in lines]) for p, lines in enumerate(reads[3], 1)])
print("Notes seen - Power BI:", len(NOTES_PBI), "| Databricks:", len(NOTES_DBX))

# ---- v16: what changed since the last run (a small "snapshot" of the words on each page is saved every run) ----
import json, glob
SNAP_DIR = os.path.join(globals().get("OUT_ROOT", OUT_DIR), "snapshots"); os.makedirs(SNAP_DIR, exist_ok=True)
NUMTOK = re.compile(r"[-+$▲▼↑↓△Δ]*\d[\d,.]*\s*[KMB%]?")
SNAP_SKIP = ("weekshown", "lastupdated", "dataupdated", "asof", "walmartweek", "refreshed", "executiveread", "bottomline", "pageof")
def phrase(t):
    t = re.sub(r"[^A-Za-z&%/ ]", " ", NUMTOK.sub(" ", t)); return re.sub(r"\s+", " ", t).strip()
def page_phrases(pages_lines):
    out = {}
    for pg, lines in pages_lines:
        ph = {phrase(t) for t in lines}
        out[str(pg)] = sorted(p for p in ph if keep_label(p))
    return out
def keep_label(p):
    """v17.4: a short, clean label (row / column / table name). Used for today's snapshot AND to clean older snapshots."""
    return (len(raw(p)) >= 4 and re.search(r"[A-Za-z]{3}", p) and not any(k in raw(p) for k in SNAP_SKIP)
            and len(p.split()) <= 6                                      # long sentences (Executive Read, footnotes, glossary) change every day
            and sum(len(w) == 1 for w in p.split()) < 2                  # jumbled text from overlapping PDF layers ("R x e rcMh")
            and not re.search(r"[a-z][A-Z][a-z]*[A-Z]|\b[A-Z]{2}[a-z]{3,}", p)   # "VKisits", "rcMh"
            and not re.search(r"([A-Za-z])\1\1", p)                    # "WWeeeekk" - the same letter printed 3 times
            and not any(raw(w) in raw(p) for w in SKIP_PHRASES))         # 'not final' labels are reported separately
def page_raw(pages_lines): return {str(pg): raw(" ".join(lines)) for pg, lines in pages_lines}
SNAP = {"date": TODAY, "time": now.strftime("%H:%M"), "week": WEEK if "WEEK" in globals() else "",
        "pbi": page_phrases([(p, (txt or "").splitlines()) for p, txt in enumerate(pbi_pages, 1)]),
        "dbx": page_phrases([(p, [" ".join(x for x, _ in ln) for ln in lines]) for p, lines in enumerate(reads[3], 1)]),
        "pbi_raw": page_raw([(p, (txt or "").splitlines()) for p, txt in enumerate(pbi_pages, 1)]),
        "dbx_raw": page_raw([(p, [" ".join(x for x, _ in ln) for ln in lines]) for p, lines in enumerate(reads[3], 1)]),
        "pbi_npages": len(pbi_pages), "dbx_npages": len(reads[3]),
        "pending": [{"page": b["page"], "text": b["text"], "rows": [nm for nm, _ in b["lines"]]} for b in PENDING]}
def words(ph): return {w.lower() for p in ph for w in re.findall(r"[A-Za-z]{3,}", p)}
prev_files = sorted(f for f in glob.glob(os.path.join(SNAP_DIR, "snapshot_*.json")) if os.path.basename(f) < f"snapshot_{TODAY}")
PREV = json.load(open(prev_files[-1], encoding="utf-8")) if prev_files else None
if PREV:                                   # v17.4: clean the old snapshot with today's rules (older versions saved sentences and jumbles)
    for side in ("pbi", "dbx"):
        PREV.setdefault(side + "_raw", {pg: raw(" ".join(ph)) for pg, ph in PREV[side].items()})   # keep ALL old text for the "was it there?" check
        PREV[side] = {pg: [p for p in ph if keep_label(p)] for pg, ph in PREV[side].items()}
CHANGES = []
if PREV:
    for side, label, tabname in (("pbi", "Power BI", lambda p: PBI_TAB.get(int(p), f"page {p}")), ("dbx", "Databricks", lambda p: TAB_NAMES.get(int(p), f"page {p}"))):
        n_now, n_old = SNAP.get(side + "_npages"), PREV.get(side + "_npages")
        if n_old and n_now != n_old: CHANGES.append(f"{label}: the PDF has {n_now} pages today (last run: {n_old}). Check that the full report was downloaded.")
        for pg in sorted(set(SNAP[side]) & set(PREV[side]), key=int):       # pages on both days only; a missing page is reported once, above
            now_ph, old_ph = set(SNAP[side].get(pg, [])), set(PREV[side].get(pg, []))
            now_w, old_w = words(now_ph), words(old_ph)
            # report a line only if it has a word the other run did not have on that page (stops noise from lines split differently)
            old_raw = PREV.get(side + "_raw", {}).get(pg, raw(" ".join(old_ph))); now_raw = SNAP[side + "_raw"].get(pg, "")
            # v17.3: a label counts as new only if its letters do not appear anywhere on that page last time (and the other
            # way round for gone). Picture-reading joins or splits words differently each day; this ignores that.
            new = [p for p in sorted(now_ph - old_ph) if words([p]) - old_w and raw(p) not in old_raw
                   and not any(raw(w) in raw(p) for w in SKIP_PHRASES)]                  # 'not final' labels are reported below
            gone = [p for p in sorted(old_ph - now_ph) if words([p]) - now_w and raw(p) not in now_raw
                    and not any(raw(w) in raw(p) for w in SKIP_PHRASES)]
            if new: CHANGES.append(f"{label} · {tabname(pg)}: new text: " + " | ".join(f'"{x}"' for x in new[:8]) + (f" (+{len(new) - 8} more)" if len(new) > 8 else ""))
            if gone: CHANGES.append(f"{label} · {tabname(pg)}: text gone: " + " | ".join(f'"{x}"' for x in gone[:8]) + (f" (+{len(gone) - 8} more)" if len(gone) > 8 else ""))
    # v17.3: compare the 'not final' labels by page and label text (row names under a box can come out jumbled)
    old_p = {(p["page"], raw(p.get("text", "Pending Validation"))) for p in PREV.get("pending", [])}
    now_p = {(b["page"], raw(b["text"])) for b in PENDING}
    for p in PREV.get("pending", []):
        if (p["page"], raw(p.get("text", "Pending Validation"))) not in now_p:
            CHANGES.append(f"Power BI · {PBI_TAB.get(p['page'], p['page'])}: '{p.get('text', 'Pending Validation')}' is GONE (those rows are compared again today)")
    for b in PENDING:
        if (b["page"], raw(b["text"])) not in old_p:
            CHANGES.append(f"Power BI · {PBI_TAB.get(b['page'], b['page'])}: NEW '{b['text']}' label (rows under it are not compared)")
SNAP_FILE = os.path.join(SNAP_DIR, f"snapshot_{TODAY}.json"); json.dump(SNAP, open(SNAP_FILE, "w", encoding="utf-8"), indent=1)
PREV_LABEL = PREV["date"] if PREV else None
print("Compared with the snapshot of:", PREV_LABEL or "none yet (first run - changes will show from the next run)", "| changes found:", len(CHANGES))
for c in CHANGES: print("   -", c)

# ---- AUTOMATIC: what is in Databricks but not in Power BI (no names listed anywhere) ----
# Rows   : a name followed by 3+ numbers whose name does not appear on the matching Power BI page -> one "No match" line each
# Labels : column headers / words that do not appear on the matching Power BI page -> listed, and an alert (possible new column)
PBI_OF = {t[1]: t[2] for t in TABLES}                       # Databricks page -> Power BI page
PBI_TEXT = {p: raw(t) for p, t in enumerate(pbi_pages, 1)}
IGN = [raw(x) for x in EXTRA_IGNORE]
def on_pbi(key, dpage):
    text = PBI_TEXT.get(PBI_OF.get(dpage), "")
    if not key or key in text: return True
    n = len(key)
    return any(difflib.SequenceMatcher(None, key, text[i:i + n]).ratio() >= 0.85 for i in range(0, max(1, len(text) - n + 1), 2))
KNOWN_ROWS = {raw(n) for tb in TABLES for row in (tb[6] or []) for n in spec(row)[0]}   # all row names + their other names
def known_row(k): return k in KNOWN_ROWS or any(difflib.SequenceMatcher(None, k, c).ratio() >= 0.85 for c in KNOWN_ROWS)
extra_rows, extra_labels = {}, {}            # headers are no longer reported (too noisy); new columns show up as a tab % drop
for pg, lines in enumerate(reads[3], 1):
    if pg not in PBI_OF: continue
    for ln in lines:
        if not ln: continue
        name = ln[0][0]; k = raw(name)
        nvals = sum(1 for t, s in ln for kind, x, cf in pieces(t, s) if kind == "val")
        if nvals < 3 or len(k) < 3 or re.fullmatch(r"[-+$▲▼Δ\s\d.,%KMB()]+", name): continue
        if re.fullmatch(r"r\d{1,3}", k) or re.match(r"(wk|week|page)\d", k): continue   # map tiles, chart week labels, page numbers
        if any(i and i in k for i in IGN) or known_row(k) or on_pbi(k, pg): continue
        extra_rows[(pg, k)] = (name, nvals)
extra_cols = {}                              # table -> number of extra columns in Databricks
_d_rows = dbx_rows_from_lines(reads[3])
for table, dp, pp, kind, cols, types, rows in TABLES:
    if kind != "plain" or not cols: continue
    extras = []
    for row in rows:
        names, present = spec(row); n = len(present or cols)
        d = next((r for r in _d_rows if r["page"] == dp and dbx_name_ok(r["key"], names)), None)
        if d: extras.append(len(d["vals"]) - n)
    # chart labels next to a table give each row a different count; a real new column adds the SAME count to every row
    if len(extras) >= 3 and len(set(extras)) == 1 and extras[0] > 0:
        extra_cols[table] = (TAB_NAMES[dp], extras[0])
print(f"Extra columns in Databricks (not in Power BI): {len(extra_cols)}")
for t, (tab, k) in extra_cols.items(): print(f"   - {tab}: {t} table has {k} extra column(s)")
for (pg, k), (name, nv) in sorted(extra_rows.items()):
    res.loc[len(res)] = {"table": "Extra in Databricks", "row": name, "column": "whole row", "Databricks": f"row with {nv} numbers",
                         "Power BI": "(row not in Power BI)", "Match?": "No match",
                         "Note": "This row is in the Databricks dashboard but not in Power BI.", "tab": TAB_NAMES[pg]}
print(f"Extra rows in Databricks (not in Power BI): {len(extra_rows)}")
for (pg, k), (name, nv) in sorted(extra_rows.items()): print(f"   - {TAB_NAMES[pg]}: {name} ({nv} numbers)")

# ---- v16.9: the other way round - rows / columns in Power BI that the Databricks dashboard does not have ----
DBX_OF = {t[2]: t[1] for t in TABLES}                       # Power BI page -> Databricks page
DBX_TEXT = {p: raw(" ".join(t for ln in lines for t, _ in ln)) for p, lines in enumerate(reads[3], 1)}
def on_dbx(key, ppage):
    text = DBX_TEXT.get(DBX_OF.get(ppage), "")
    if not key or key in text: return True
    n = len(key)
    return any(difflib.SequenceMatcher(None, key, text[i:i + n]).ratio() >= 0.85 for i in range(0, max(1, len(text) - n + 1), 2))
ALL_NAMES = [nm for tb in TABLES for row in (tb[6] or []) for nm in spec(row)[0]]
pbi_extra_rows = {}
for r in pbi_rows:
    k, name = r["key"], r["name"]
    if r["page"] not in DBX_OF or len(r["vals"]) < 3 or len(k) < 3: continue
    if re.fullmatch(r"r\d{1,3}", k) or re.match(r"(wk|week|page)\d", k): continue
    if any(raw(w) in k for w in WARN_WORDS) or "pending" in k: continue                 # warning labels, not rows
    if re.search(r"\d", name) or name.lower().count(" vs ") >= 2: continue               # jumbled text / map tiles / chart legends
    if any(pbi_kind(k, [nm]) for nm in ALL_NAMES) or any(k.startswith(raw(nm)) for nm in ALL_NAMES if len(raw(nm)) >= 5): continue
    if any(len(raw(nm)) >= 4 and difflib.SequenceMatcher(None, sorted(k), sorted(raw(nm) * 2)).ratio() >= 0.9 for nm in ALL_NAMES): continue   # letters of a known name printed twice
    if any(i and i in k for i in IGN) or known_row(k) or on_dbx(k, r["page"]): continue
    if any(b["page"] == r["page"] and any(raw(nm) == k for nm, _ in b["lines"]) for b in PENDING): continue
    pbi_extra_rows[(r["page"], k)] = (name, len(r["vals"]))
pbi_extra_cols = {}
for table, dp, pp, kind, cols, types, rows in TABLES:
    if kind != "plain" or not cols: continue
    extras = []
    for row in rows:
        names, present = spec(row); n = len(present or cols)
        p = next((r for r in pbi_rows if r["page"] == pp and pbi_kind(r["key"], names) == "exact"), None)
        if p: extras.append(len(p["vals"]) - n)
    if len(extras) >= 3 and len(set(extras)) == 1 and extras[0] > 0:      # every row has the same number of extra values
        pbi_extra_cols[table] = (TAB_NAMES[dp], extras[0])
# listed in the email and chart only (not counted in the %), until the check has run cleanly for a few days
print(f"Extra rows in Power BI (not in Databricks): {len(pbi_extra_rows)}")
for (pg, k), (name, nv) in sorted(pbi_extra_rows.items()): print(f"   - {PBI_TAB.get(pg, pg)}: {name} ({nv} numbers)")
print(f"Extra columns in Power BI (not in Databricks): {len(pbi_extra_cols)}")
for t, (tab, k) in pbi_extra_cols.items(): print(f"   - {tab}: {t} table has {k} extra column(s)")

m = re.search(r"Last Updated\s*:?\s*([0-9/]+\s+[0-9:]+\s*[AP]M)", " ".join(pbi_pages)); PBI_TIME = m.group(1) if m else "not found in the PDF"
wk = next((t for ln in reads[3][0] for t, s in ln if "WEEKSHOWN" in t.upper().replace(" ", "")), "")
WEEK = re.sub(r"(?i)week\s*shown\s*:?\s*", "", wk).strip() or "week not read"
ORDER = ["Match", "Match – style only", "No match", CHECK]
n = res["Match?"].value_counts().reindex(ORDER, fill_value=0)
found_all = len(res); total, read = len(res) - n_skip, len(res) - n_skip - n[CHECK]
PCT = (n["Match"] + n["Match – style only"]) / max(read, 1) * 100
print("Power BI last updated:", PBI_TIME, "| Week on the Databricks PDF:", WEEK)
print(f"{PCT:.1f}% the same (of the {read} cells read on both sides)  |  " + "  |  ".join(f"{k}: {v}" for k, v in n.items()) + f"  |  Not compared: {n_skip}")
by_tab = res.groupby("tab")["Match?"].value_counts().unstack(fill_value=0).reindex(index=list(TAB_NAMES.values()), columns=ORDER, fill_value=0)

# ---- ALERTS: stop before anything is sent when the result does not look like a normal day ----
ALERTS = []
# a) same days? compare the H&W Merch Sales KPI card. On a normal day both show the same number;
#    if one report is missing a day, they differ a lot (Dec 9: $588.9M vs $416.0M).
def money(v):
    m = re.search(r"(-?)\$?([\d.]+)\s*([KMB])", str(v))
    return (-1 if m.group(1) else 1) * float(m.group(2)) * {"K": 1e3, "M": 1e6, "B": 1e9}[m.group(3)] if m else None
k = res[(res["table"] == "KPI cards") & (res["row"] == "H&W Merch Sales") & (res["column"] == "Actual")]
if len(k):
    d, p = money(k.iloc[0]["Databricks"]), money(k.iloc[0]["Power BI"])
    if d and p and abs(d - p) / max(abs(d), abs(p)) > 0.05:
        ALERTS.append(f"H&W Merch Sales differs by {abs(d - p) / max(abs(d), abs(p)) * 100:.0f}% (Databricks {k.iloc[0]['Databricks']}, Power BI {k.iloc[0]['Power BI']}). "
                      "The two reports are probably not on the same days - check the refresh time on both.")
# b) too many mismatches overall, or one tab much worse than usual
NOMATCH_LIMIT, TAB_LIMIT = 0.05, 80.0          # normal days: about 1-3% no match, every tab above 95%
if n["No match"] / max(total, 1) > NOMATCH_LIMIT:
    ALERTS.append(f"{n['No match']} of {total} numbers do not match ({n['No match'] / max(total, 1) * 100:.0f}%). Normal days are about 1-3%.")
for tab, row in by_tab.iterrows():
    tot_tab = row.sum(); ok = row["Match"] + row["Match – style only"]
    if tot_tab and ok / tot_tab * 100 < TAB_LIMIT:
        ALERTS.append(f"{tab}: only {ok / tot_tab * 100:.0f}% match. A layout change or a date gap on this tab is likely.")
# c) the Databricks dashboard has columns Power BI does not have
for note in sorted(LAYOUT_NOTES): ALERTS.append("Layout: " + note + ". Tell Venkat before changing anything.")
if ALERTS:
    print("\n" + "!" * 70 + "\nALERT - do not send today's results yet:")
    for a in ALERTS: print(" -", a)
    print("!" * 70)
else:
    print("No alerts: dates, layout and mismatch count look normal.")
display(spark.createDataFrame(by_tab.reset_index()))
display(spark.createDataFrame(res[res["Match?"] != "Match"].astype(str)))

# COMMAND ----------
# MAGIC %md
# MAGIC ## Step 7: make the Excel

# COMMAND ----------
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
FILL = {"Match": "C6E0B4", "Match – style only": "FFE699", "No match": "F8CBAD", CHECK: "D9D9D9", SKIP: "BDD7EE"}
FIX = {"Match": "No", "Match – style only": "No", "No match": "Investigate", CHECK: "Check manually", SKIP: "No - not compared"}
wb = Workbook(); ws = wb.active; ws.title = "Summary"
ws["A1"] = f"{REPORT}: Power BI PDF vs Databricks PDF (automated, tables and KPI cards)"; ws["A1"].font = Font(bold=True, size=14)
for i, (a, b) in enumerate([("Week", WEEK), ("Power BI last updated", PBI_TIME), ("Run on", now.strftime("%Y-%m-%d %I:%M %p")), ("Databricks side", "read from the PDF as a picture (OCR), three reads")], 2):
    ws.cell(i, 1, a); ws.cell(i, 2, b)
# v17.1: same counting as the chart and email - % of ALL numbers found (not-compared numbers count as not confirmed)
HDR = ["Tab", "Total numbers", "Compared"] + ORDER + ["Not compared", "Match % (of all numbers)"]
for j_, h in enumerate(HDR, 1):
    c = ws.cell(7, j_, h); c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F3864")
_bt = res.groupby("tab")["Match?"].value_counts().unstack(fill_value=0).reindex(index=list(TAB_NAMES.values()), columns=ORDER + [SKIP], fill_value=0)
_first = 8
for i, (tab, r) in enumerate(_bt.iterrows(), _first):
    ws.cell(i, 1, tab)
    for k_, key in enumerate(ORDER + [SKIP]): ws.cell(i, 4 + k_, int(r[key]))          # D..H: Match, Style, No match, Check, Not compared
    ws.cell(i, 3, f"=SUM(D{i}:G{i})")                                                  # compared
    ws.cell(i, 2, f"=C{i}+H{i}")                                                       # total = compared + not compared
    ws.cell(i, 9, f"=IF(B{i}=0,0,(D{i}+E{i})/B{i})"); ws.cell(i, 9).number_format = "0.0%"
i += 1; _last = i - 1
ws.cell(i, 1, "All tabs").font = Font(bold=True)
for col in "BCDEFGH": ws[f"{col}{i}"] = f"=SUM({col}{_first}:{col}{_last})"; ws[f"{col}{i}"].font = Font(bold=True)
ws.cell(i, 9, f"=IF(B{i}=0,0,(D{i}+E{i})/B{i})"); ws.cell(i, 9).number_format = "0.0%"; ws.cell(i, 9).font = Font(bold=True)
ws.cell(i + 2, 1, "Not compared = a report marks the number as not final (e.g. 'Pending Validation'). Reasons are in the tab sheets.").font = Font(italic=True, color="6B7280")
for col, w in zip("ABCDEFGHI", [34, 14, 12, 10, 18, 11, 16, 14, 24]): ws.column_dimensions[col].width = w
for tab in TAB_NAMES.values():
    sh = wb.create_sheet(tab)
    sh.append(["Metric / KPI", "Where it is", "Databricks value", "Power BI value", "Match?", "Fix needed?", "Comments"])
    for c in sh[1]: c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1F3864")
    for r in res[res["tab"] == tab].to_dict("records"):
        sh.append([f"{r['row']} – {r['column']}", r["table"], r["Databricks"], r["Power BI"], r["Match?"], FIX[r["Match?"]], r["Note"]])
        sh.cell(sh.max_row, 5).fill = PatternFill("solid", fgColor=FILL[r["Match?"]])
    for col, w in zip("ABCDEFG", [58, 28, 18, 18, 20, 16, 70]): sh.column_dimensions[col].width = w
    sh.freeze_panes = "A2"; sh.auto_filter.ref = f"A1:G{sh.max_row}"
XLSX = os.path.join(OUT_DIR, f"Validation_auto_{TODAY}.xlsx")
# v17.1: saving an Excel straight into the Workspace folder can fail without an error (Dec 14), most often when a file
# with the same name is already there. Save on the cluster disk first, then copy, then check it is really there.
import shutil
_tmp = "/tmp/" + os.path.basename(XLSX); wb.save(_tmp)
if os.path.exists(XLSX): os.remove(XLSX)
shutil.copy(_tmp, XLSX)
if os.path.exists(XLSX) and os.path.getsize(XLSX) > 0: print("Excel saved:", XLSX, f"({os.path.getsize(XLSX):,} bytes)")
else: print("*** EXCEL NOT SAVED ***  A copy is on the cluster at", _tmp, "- run this cell again.")

# COMMAND ----------
# MAGIC %md
# MAGIC ## Step 8: make the chart

# COMMAND ----------
import matplotlib.pyplot as plt
from matplotlib.patches import Patch
COL = ["#2E9E5B", "#E8A93B", "#D64545", "#9AA0A6"]; INK, MUTED = "#1A1A1A", "#6B7280"
SKIP_COL = "#6FA8DC"                                   # blue = not compared (Pending Validation in Power BI)
ORD5, COL5 = ORDER + [SKIP], COL + [SKIP_COL]
n5 = list(n) + [n_skip]
by_tab5 = res.groupby("tab")["Match?"].value_counts().unstack(fill_value=0).reindex(index=list(TAB_NAMES.values()), columns=ORD5, fill_value=0)
fig = plt.figure(figsize=(15, 10.5)); fig.patch.set_facecolor("white")
gs = fig.add_gridspec(1, 2, width_ratios=[1, 1.25], left=0.02, right=0.97, top=0.80, bottom=0.47, wspace=0.12)
ax = fig.add_subplot(gs[0, 0])
ax.pie([v for v in n5 if v], colors=[c for c, v in zip(COL5, n5) if v], startangle=90, counterclock=False, wedgeprops=dict(width=0.34, edgecolor="white", linewidth=3))
PCT_ALL = (n["Match"] + n["Match – style only"]) / max(found_all, 1) * 100
ax.text(0, 0.06, f"{PCT_ALL:.1f}%", ha="center", va="center", fontsize=36, fontweight="bold", color=INK)
ax.text(0, -0.28, f"of all {found_all} numbers", ha="center", va="center", fontsize=11, color=MUTED)
ax.set_title("Overall (all tabs)", fontsize=15, fontweight="bold", color=INK, pad=10)
ax.text(0, -1.20, f"{n['Match']} match · {n['Match – style only']} style only · {n['No match']} no match · {n[CHECK]} to check · {n_skip} not compared", ha="center", va="top", fontsize=12, color=MUTED)
ax.text(0, -1.38, f"{found_all} numbers found · {n_skip} not compared · {total} compared", ha="center", va="top", fontsize=11, color=MUTED)
bx = fig.add_subplot(gs[0, 1])
for xi, (tab, r) in enumerate(by_tab5.iterrows()):
    tot, bottom = max(r.sum(), 1), 0
    for k, c in zip(ORD5, COL5):
        h = r[k] / tot * 100
        if h > 0: bx.bar(xi, h, bottom=bottom, color=c, width=0.6, edgecolor="white", linewidth=2)
        bottom += h
    bx.text(xi, 102, f"{(r['Match'] + r['Match – style only']) / tot * 100:.1f}%", ha="center", va="bottom", fontsize=14, fontweight="bold", color=INK)
    bx.text(xi, -4, tab.replace(" & ", " &\n"), ha="center", va="top", fontsize=12, color=INK)
    bx.text(xi, -17, f"{r['Match']} match\n{r['Match – style only']} style only\n{r['No match']} no match\n{r[CHECK]} to check" + (f"\n{r[SKIP]} not compared" if r[SKIP] else ""), ha="center", va="top", fontsize=9.5, color=MUTED, linespacing=1.4)
bx.set_xlim(-0.6, len(by_tab) - 0.4); bx.set_ylim(0, 100); bx.axis("off")
bx.set_title("By tab (% of all numbers)", fontsize=15, fontweight="bold", color=INK, pad=34)
fig.legend(handles=[Patch(color=c, label=l) for c, l in zip(COL5, ORDER + ["Not compared"])], loc="upper right", bbox_to_anchor=(0.99, 0.965), frameon=False, fontsize=10.5, labelcolor=INK, ncol=3)
fig.text(0.03, 0.93, f"{REPORT} (Power BI vs Databricks)", fontsize=20, fontweight="bold", color=INK)
fig.text(0.03, 0.875, f"As of {now.strftime('%b %d, %Y')}  ·  {WEEK}", fontsize=11, color=MUTED)
fig.text(0.03, 0.005, "Automated PDF vs PDF check of tables and KPI cards. Charts and maps are not included.", fontsize=9, color=MUTED)
import textwrap
def _short(items, k=4): return items[:k] + ([f"+{len(items) - k} more (see email)"] if len(items) > k else [])
_pend = [f"{t} ({len(g)}) – {why}" for (why, t), g in res[res["Match?"] == SKIP].groupby(["Reason", "tab"])]
_chk = [f"{t} → {rw} ({len(g)})" for (t, rw), g in res[res["Match?"] == CHECK].groupby(["tab", "row"])]
_new = [f"{TAB_NAMES[pg]}: {name}" for (pg, k), (name, nv) in sorted(extra_rows.items())] + [f"{tab}: {t} +{k} col" for t, (tab, k) in extra_cols.items()]
_newp = [f"{PBI_TAB.get(pg, pg)}: {name}" for (pg, k), (name, nv) in sorted(pbi_extra_rows.items())] + [f"{tab}: {t} +{k} col" for t, (tab, k) in pbi_extra_cols.items()]
NOTES = [("Not compared", _pend, "#1F4E79"), ("To check by eye", _chk, "#1F4E79"),
         ("New in Databricks (not in Power BI)", _new, "#B42318"), ("New in Power BI (missing in Databricks)", _newp, "#B42318")]
y = 0.285
for title, items, colr in NOTES:
    fig.text(0.03, y, f"{title}:" + ("" if items else "  none"), fontsize=10, fontweight="bold", color=(colr if items else MUTED)); y -= 0.028
    for it in _short(items):
        fig.text(0.05, y, "• " + textwrap.shorten(it, 110, placeholder="…"), fontsize=9.5, color=INK); y -= 0.024
    y -= 0.006
PNG = os.path.join(OUT_DIR, f"Validation_chart_{TODAY}.png"); plt.savefig(PNG, dpi=140); plt.show(); print("Chart saved:", PNG)

# COMMAND ----------
# MAGIC %md
# MAGIC ## Step 9: the email text
# MAGIC Copy this into your email, paste the chart, and attach the Excel.

# COMMAND ----------
L = (["*** DO NOT SEND - ALERTS ***"] + [f"- {a}" for a in ALERTS] + [""]) if ALERTS else []
L += [f"Subject: {REPORT} Validation | Power BI vs Databricks | {WEEK} ({now.strftime('%b %d, %Y')})", "", "Hi Team,", "",
     f"Attached is the automated PDF vs PDF validation of the {REPORT} as of {now.strftime('%b %d, %Y')}. Power BI last updated: {PBI_TIME}.", "",
     f"Overall, {PCT_ALL:.1f}% of all {found_all} metrics match (tables and KPI cards). {total} were compared and {n_skip} were not compared (see the reasons below):", "",
     f"- {n['Match']} Matches", f"- {n['Match – style only']} Style/formatting differences only", f"- {n['No match']} Mismatches", f"- {n[CHECK]} to check manually", f"- {n_skip} Not compared (a report says the number is not final)", ""]
mm = res[res["Match?"] == "No match"].to_dict("records")

# ---- v16: always say what was NOT compared and why, what notes are on the reports, and what changed ----
def grouped(df):
    out = []
    for (tab, table, row), g in df.groupby(["tab", "table", "row"], sort=False):
        out.append(f"   - {tab} → {table} → {row} ({len(g)} number{'s' if len(g) > 1 else ''})" + (f": {g.iloc[0]['Note']}" if g.iloc[0]["Note"] and g.iloc[0]["Match?"] == CHECK else ""))
        if g.iloc[0]["Match?"] == CHECK:
            out += [f"        · {r['column']}: Databricks {r['Databricks'] or '(not read)'} | Power BI {r['Power BI'] or '(not read)'}" for r in g.to_dict("records")]
    return out
skipped, unread = res[res["Match?"] == SKIP], res[res["Match?"] == CHECK]
L += ["Not compared today, and why:"]
_no = 0
for why, g in skipped.groupby("Reason", sort=False):
    _no += 1; L += [f"{_no}. {why} ({len(g)} numbers) - not compared:"] + grouped(g)
if len(unread): _no += 1; L += [f"{_no}. Could not be read cleanly ({len(unread)} numbers) - please check these by eye:"] + grouped(unread)
if not len(skipped) and not len(unread): L += ["- Nothing. Every number found was compared."]
L += [""]
if NOTES_PBI or NOTES_DBX:
    L += ["Notes seen on the reports (numbers here were still compared):"]
    L += [f"- Power BI · {PBI_TAB.get(pg, f'page {pg}')}: {t}" for pg, t in NOTES_PBI]
    L += [f"- Databricks · {TAB_NAMES.get(pg, f'page {pg}')}: {t}" for pg, t in NOTES_DBX]
    L += [""]
# v17.5: "What changed since the last run" is no longer in the email (it is still printed in the notebook, Step 5)

# ---- automatic summary of how big the mismatches are ----
def _val(v):
    t = str(v).replace(",", "").replace("Δ", "").replace("pts", "").strip()
    m = re.search(r"(-?)\$?(\d+(?:\.\d+)?)\s*([KMB%]?)", t)
    if not m: return None, None
    x = float(m.group(2)) * (-1 if m.group(1) else 1)
    unit = m.group(3) or ("$" if "$" in t else "pts")
    return x * {"K": 1e3, "M": 1e6, "B": 1e9}.get(unit, 1), ("%" if unit == "%" else "pts" if unit == "pts" else "amt")
def size_group(r):
    if r["Databricks"] == "(row not in Databricks)": return "Row only in Power BI"
    if r["Power BI"] in ("(row not in Power BI)",) or r["column"] == "whole row": return "Row only in Databricks"
    (a, ua), (b, ub) = _val(r["Databricks"]), _val(r["Power BI"])
    if a is None or b is None or ua != ub: return "Different format - check by eye"
    if ua in ("%", "pts"):
        d = abs(a - b)
        return "Rounding level (0.1-0.2 pts)" if d <= 0.25 else "Small (0.3-1.0 pts)" if d <= 1.0 else "Large (over 1 pt)"
    rel = abs(a - b) / max(abs(a), abs(b), 1e-9) * 100
    return "Rounding level (under 0.5%)" if rel < 0.5 else "Small (0.5-1%)" if rel <= 1 else "Large (over 1%)"
SIZE = pd.Series([size_group(r) for r in mm], dtype=object).value_counts() if mm else pd.Series(dtype=int)
SUMMARY_LINES = [f"- {k}: {v}" for k, v in SIZE.items()]
print("Mismatch size summary:"); print("\n".join(SUMMARY_LINES) or "- none")
L += (["How big the mismatches are:"] + SUMMARY_LINES + [""]) if mm else []
L += (["Mismatches:"] + [f"- {r['tab']}: {r['row']} – {r['column']} ({r['Databricks']} vs {r['Power BI']})" for r in mm]) if mm else ["No mismatches today."]
if extra_rows or extra_cols:
    L += ["", "New in the Databricks dashboard (not in Power BI):"]
    L += [f"- {TAB_NAMES[pg]}: row '{name}'" for (pg, k), (name, nv) in sorted(extra_rows.items())]
    L += [f"- {tab}: {t} table has {k} extra column(s)" for t, (tab, k) in extra_cols.items()]
L += ["", "New in Power BI (missing in the Databricks dashboard):"]
L += ([f"- {PBI_TAB.get(pg, pg)}: row '{name}'" for (pg, k), (name, nv) in sorted(pbi_extra_rows.items())]
      + [f"- {tab}: {t} table has {k} extra column(s) in Power BI" for t, (tab, k) in pbi_extra_cols.items()]) or ["- None. Every Power BI row and column is in Databricks."]
L += ["", "The attached Excel has the detailed results by tab.", "", "Thanks,", SIGN_OFF]
EMAIL = "\n".join(L); print(EMAIL); print("\n" + "-" * 30 + " end of email " + "-" * 30)
_ = open(os.path.join(OUT_DIR, f"Validation_email_{TODAY}.txt"), "w", encoding="utf-8").write(EMAIL)

# COMMAND ----------
# MAGIC %md
# MAGIC ## Step 10: why is a row in "Check manually"?
# MAGIC For each row the code could not read, this prints what the picture-reader saw near it. Send a photo of this if any row is still in Check manually.

# COMMAND ----------
todo = res[res["Match?"] == CHECK].drop_duplicates(["table", "row"])
print("Rows still in Check manually:", len(todo))
PAGE = {t[0]: t[1] for t in TABLES}
for r in todo.to_dict("records"):
    pg, key = PAGE[r["table"]], raw(r["row"])[:5]
    want = {num(v) for v in res[(res["table"] == r["table"]) & (res["row"] == r["row"])]["Power BI"] if v}
    print(f"\n=== {r['table']} / {r['row']} (Databricks PDF page {pg}) ===")
    for ln in reads[3][pg - 1]:
        if any(key in raw(t) or num(t.replace(" ", "")) in want for t, s in ln):
            print("   ", " | ".join(f"{t} [{s:.2f}]" for t, s in ln))