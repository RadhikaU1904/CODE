# Databricks notebook source
# MAGIC %md
# MAGIC # Compare two PDFs (OCR on both, no manual list)
# MAGIC Reads both PDFs as pictures, finds the tables and KPI cards in each, pairs the same row in both (any page order), and compares the numbers. Only reads the PDFs and saves one Excel in your folder.

# COMMAND ----------

# MAGIC %pip install pypdfium2 rapidocr-onnxruntime openpyxl

# COMMAND ----------

# STEP 1 - the only thing you change: the two PDF paths
PDF_A  = "/Workspace/Users/your.name/powerbi.pdf"       # for example the Power BI PDF
PDF_B  = "/Workspace/Users/your.name/databricks.pdf"    # for example the Databricks PDF
NAME_A, NAME_B = "Power BI", "Databricks"
OUT_DIR = "."

# COMMAND ----------

# STEP 2 - rules (nothing to change)
import re, datetime
import pandas as pd
ONE = r"-?\$?\d[\d,]*\.?\d*[KMB%]?|NA"                       # one number: $402.4M, -9.8%, 1,775, NA
NUMS = re.compile(rf"(?:{ONE})(?:\s*(?:Δ|△|pts))?")
def split_piece(t):
    """one piece of text from the picture -> ('name', text) or ('vals', [numbers])"""
    t = t.replace("−", "-").replace("–", "-").strip(" ▲▼↑↓")
    t = re.sub(r"(-?\d+\.\d+)\s?[AΔ△∆±]+(?=\s|$)", r"\1 Δ", t)       # the picture reads the Δ sign as 'A' or '±': '2.9A', '3.5 ±' -> '2.9 Δ'
    t = re.sub(r"(\d[KMB%]?)\s?[^\w\s$%.,()\-Δ]+(?=\s|$)", r"\1", t)       # any other stray symbol right after a number is dropped            # the picture often reads the Δ sign as 'A': '2.9A' -> '2.9 Δ'
    if not t: return None
    if re.fullmatch(rf"(?:(?:{ONE})\s*(?:Δ|△|pts)?\s*)+", t): return ("vals", [m.strip() for m in NUMS.findall(t)])
    m = re.match(rf"^(.*?[A-Za-z)%$])\s+((?:(?:{ONE})\s*(?:Δ|△|pts)?\s*)+)$", t)       # 'Pharmacy $406.3M -$1.9M' read as one piece
    if m and any(c.isdigit() for c in m.group(2)): return ("both", m.group(1).strip(), [x.strip() for x in NUMS.findall(m.group(2))])
    return ("name", t)
def to_lines(result, gap=None):
    """group pieces into lines: a piece joins a line only if it sits at the same height as that line's first piece
       (half a text-height apart at most), so two table rows that are close together are never glued into one.
       Then a line that has only numbers (no name) is joined to the closest line just above or below that has a name,
       if their numbers sit in different columns - this catches numbers printed a little higher or lower than their name."""
    items = []
    for b, t, s in (result or []):
        ys, xs = [p[1] for p in b], [p[0] for p in b]
        items.append((sum(ys) / 4, sum(xs) / 4, max(ys) - min(ys), max(xs) - min(xs), t, float(s)))
    items.sort()
    lines = []                                   # each line: [anchor_y, height, [(x, width, t, s)]]
    for y, x, h, w, t, s in items:
        if lines and abs(y - lines[-1][0]) <= 0.5 * max(h, lines[-1][1]):
            lines[-1][2].append((x, w, t, s))
        else:
            lines.append([y, h, [(x, w, t, s)]])
    has_name = lambda ln: any((split_piece(t) or ("vals",))[0] != "vals" for x, w, t, s in ln[2])
    i = 0
    while i < len(lines):
        ln = lines[i]
        if not has_name(ln):
            best = None
            for j in (i - 1, i + 1):
                if 0 <= j < len(lines) and has_name(lines[j]):
                    d = abs(lines[j][0] - ln[0])
                    free = all(abs(x - x2) > 0.6 * ln[1] * 4 for x, _, _, _ in ln[2] for x2, _, _, _ in lines[j][2])
                    if d <= 1.2 * max(ln[1], lines[j][1]) and free and (best is None or d < best[1]): best = (j, d)
            if best:
                lines[best[0]][2] += ln[2]; lines.pop(i)
                if best[0] < i: continue
                continue
        i += 1
    return [sorted(ln[2]) for ln in lines]
def rows_from_lines(lines, page):
    """lines -> rows. Every number keeps its position (x, width) so we can check which table column it sits under."""
    rows = []
    for n, ln in enumerate(lines, 1):
        cur = None
        for x, w, t, s in ln:
            p = split_piece(t)
            if p is None: continue
            if p[0] == "name":
                cur = {"Page": page, "Line": n, "Name": p[1], "vals": [], "pos": [], "conf": [], "name_end": x + w / 2}; rows.append(cur); continue
            vals = p[2] if p[0] == "both" else p[1]
            if p[0] == "both":
                cur = {"Page": page, "Line": n, "Name": p[1], "vals": [], "pos": [], "conf": [], "name_end": x + w / 2}; rows.append(cur)
                pos = [None] * len(vals)                                   # numbers glued to a name: position unknown, always kept
            else:
                if cur is None:
                    cur = {"Page": page, "Line": n, "Name": "", "vals": [], "pos": [], "conf": []}; rows.append(cur)
                m = len(vals); left = x - w / 2                            # several numbers in one piece: share its width
                pos = [(left + w * (2 * k + 1) / (2 * m), w / m) for k in range(m)]
            cur["vals"] += vals; cur["pos"] += pos; cur["conf"] += [s] * len(vals)
    return rows

def header_lines(lines):
    """lines that carry header words: line number -> [(x, width, text)]. Numbers on the same line (chart labels beside the table)
       are ignored, so a header is still found when a chart sits next to it. A table row has only one name, so it is never a header."""
    out = {}
    small = lambda vals: all(re.fullmatch(r"\d{1,2}", v) for v in vals)
    for n, ln in enumerate(lines, 1):
        words = []
        for x, w, t, s in ln:
            p = split_piece(t)
            if p is None or VALNAME.match(_clean(t)): continue                         # '-0.9% vs LY' is a value with its label
            if p[0] == "name": words.append((x, w, p[1]))
            elif p[0] == "both" and small(p[2]): words.append((x, w, t.strip()))     # 'Week 43' is a header word, not a metric
        if len(words) >= 2: out[n] = words
    return out

def use_headers(rows, lines):
    """For each row, find its table header: a line of words above it where each word sits above 1 or 2 of the row's numbers
       (a word above 3 or more numbers is a title, not a column). Among such lines, take the one that covers the most numbers
       (the nearest one if equal). Numbers outside those columns (chart labels beside the table) are left out, every kept number
       gets its column name, and the header line just above (Week / MTD / YTD, or division names) is added as the group."""
    heads, used_heads = header_lines(lines), set()
    def above(h, v): return abs(h[0] - v[0]) <= (h[1] + v[1]) / 2 + 0.25 * max(h[1], v[1])
    for r in rows:
        r["Columns"], r["Group"], r["Left out"] = "", "", ""
        known = [p for p in r["pos"] if p]
        if len(known) < 2: continue
        cands = []
        for m in range(r["Line"] - 1, max(0, r["Line"] - 30), -1):
            if m not in heads: continue
            hs = []
            for h in heads[m]:                             # one piece that holds two or three headers ('Script vs LY AUR vs LY'): split it, one part per number under it
                inside = sorted(p[0] for p in known if abs(h[0] - p[0]) <= h[1] / 2)
                words = h[2].split()
                if 2 <= len(inside) <= 3 and len(words) >= 2 * len(inside):
                    k = len(inside); step = len(words) / k
                    hs += [(inside[i], h[1] / k, " ".join(words[round(i * step):round((i + 1) * step)])) for i in range(k)]
                else: hs.append(h)
            cols = sorted(h for h in hs if 1 <= sum(above(h, p) for p in known) <= 2)
            if len(cols) < 2: continue
            gaps = [b[0] - a[0] for a, b in zip(cols, cols[1:])]
            g = sorted(gaps)[len(gaps) // 2]
            groups, cur = [], [cols[0]]
            for h, gap in zip(cols[1:], gaps):
                if gap > 2.2 * g: groups.append(cur); cur = []
                cur.append(h)
            groups.append(cur)
            cover = lambda grp: sum(any(above(h, p) for h in grp) for p in known)
            best = max(groups, key=cover)
            if len(best) >= 2 and cover(best) >= 2: cands.append((cover(best), m, best, g))
        if not cands: continue
        cov, m, best, g = max(cands, key=lambda c: c[1])              # the nearest header line above the row
        lo = min(h[0] - h[1] / 2 for h in best) - 0.5 * g
        hi = max(h[0] + h[1] / 2 for h in best) + 0.5 * g
        keep, cols, out = [], [], []
        for k, (v, p) in enumerate(zip(r["vals"], r["pos"])):
            if p and p[0] < lo and p[0] > r.get("name_end", 1e9): keep.append(k); cols.append("(header not read)"); continue
            if p and not (lo <= p[0] <= hi): out.append(v); continue
            keep.append(k); cols.append(min(best, key=lambda h: abs(h[0] - p[0]))[2] if p else "?")
        for m2 in (m - 1, m - 2):                                           # the header line above: Week / MTD / YTD, or division names
            top = [h for h in heads.get(m2, []) if lo <= h[0] <= hi]
            if 2 <= len(top) <= len(best):
                r["Group"] = " | ".join(min(top, key=lambda h: abs(h[0] - r["pos"][k][0]))[2] if r["pos"][k] else "?" for k in keep)
                break
        r["Left out"], r["Columns"] = " ".join(out), " | ".join(cols); used_heads.add(m)
        for key in ("vals", "pos", "conf"): r[key] = [r[key][k] for k in keep]
    for r in rows:                                    # numbers sitting on a header line (chart labels) do not make a table row
        if r["Line"] in used_heads and not r["Columns"]: r["Name"] = ""
    return rows

VALNAME = re.compile(rf"^((?:{ONE})(?:\s*(?:Δ|pts))?)\s+([A-Za-z].*)$")          # '-0.9% vs LY'  ->  value, label
def vs_label(t):
    """'vs LY', 'VSLY', '1vs Plan', 'pts vs LW' -> 'vs LY', 'vs LY', 'vs Plan', 'pts vs LW'. Anything else -> None."""
    m = re.search(r"(?i)(pts\s+)?vs\s*\.?\s*([A-Za-z]+)", t or "")
    if not m or m.start() > 2: return None
    return ("pts " if m.group(1) else "") + "vs " + m.group(2)
def _clean(t):
    t = t.replace("−", "-").replace("–", "-").strip(" ▲▼↑↓")
    return re.sub(r"(-?\d+\.\d+)\s?[AΔ△∆±]+(?=\s|$)", r"\1 Δ", t)

def kpi_cards(lines, page):
    """KPI cards: a line of titles, one big number under each title, then small 'number + label' lines (for example '-0.9% vs LY').
       Returns (one row per card, the line numbers used, raw text of those lines for checking)."""
    heads, cards, used, raw = header_lines(lines), [], set(), []
    for m in sorted(heads):
        words = heads[m]
        left = min(h[0] - h[1] / 2 for h in words)
        vline, hit = None, {}
        for n in range(m + 1, min(m + 3, len(lines)) + 1):
            parsed = [(x, w, s, split_piece(t)) for x, w, t, s in lines[n - 1]]
            nums = [(x, w, p[1][0], s) for x, w, s, p in parsed if p and p[0] == "vals" and len(p[1]) == 1]
            row_name = any(p and p[0] in ("name", "both") and x + w / 2 < left for x, w, s, p in parsed)       # a table row starts with its name on the left
            h2 = {}
            for v in nums:
                i = min(range(len(words)), key=lambda i: abs(words[i][0] - v[0]))
                if abs(words[i][0] - v[0]) <= (words[i][1] + v[1]) / 2: h2.setdefault(i, v)
            if nums and not row_name and len(h2) >= 2 and len(h2) >= 0.6 * len(nums) and len(h2) >= 0.6 * len(words):
                vline, hit = n, h2; break
        if vline is None: continue
        near = lambda x: min(hit, key=lambda i: abs(words[i][0] - x))
        subs, last = {i: [] for i in hit}, vline
        for n in range(vline, min(vline + 3, len(lines)) + 1):
            has_vs = any(VALNAME.match(_clean(t)) or vs_label(_clean(t)) for x, w, t, s in lines[n - 1])
            ln, k, got = lines[n - 1], 0, False
            main_x = {hit[i][0] for i in hit} if n == vline else set()
            while k < len(ln):
                x, w, t, s = ln[k]; t2 = _clean(t); p = split_piece(t); k += 1
                vm = VALNAME.match(t2)
                if vm: subs[near(x)].append((vs_label(vm.group(2)) or vm.group(2).strip(), vm.group(1).strip(), s)); got = True   # '-0.9% vs LY'
                elif p and p[0] == "both" and len(p[2]) == 1: subs[near(x)].append((p[1], p[2][0], s)); got = True      # 'Excl. Rx AUR Deflation 9.8%'
                elif p and p[0] == "vals" and len(p[1]) == 1 and x not in main_x:
                    nxt = _clean(ln[k][2]) if k < len(ln) else ""
                    prv = next((q for q in reversed(ln[:k - 1]) if (split_piece(q[2]) or ("",))[0] == "name" and near(q[0]) == near(x)), None)
                    if vs_label(nxt): subs[near(x)].append((vs_label(nxt), p[1][0], s)); k += 1; got = True               # '-0.9%'  'VSLY'
                    else:
                        if prv is None and n == vline + 1 and not has_vs:                                                      # label sits one line up, in the same card
                            prv = next((q for q in lines[vline - 1] if (split_piece(q[2]) or ("",))[0] == "name" and near(q[0]) == near(x)), None)
                        if prv and not re.fullmatch(r"\d{1,2}", p[1][0]): subs[near(x)].append((_clean(prv[2]), p[1][0], s)); got = True   # 'Excl. Rx AUR Deflation'  '9.8%'
            if got or n == vline: last = n
            if n > vline and has_vs: break
        if sum(bool(vs_label(lab)) for i in hit for lab, v, s in subs[i]) < 2: continue      # no 'number vs LY' lines under it -> a table, not cards
        for i in sorted(hit):
            cards.append({"Page": page, "Line": m, "Name": words[i][2], "Kind": "KPI card", "Group": "", "Left out": "",
                          "Columns": " | ".join(["Value"] + [lab for lab, v, s in subs[i]]),
                          "vals": [hit[i][2]] + [v for lab, v, s in subs[i]], "pos": [None] * (1 + len(subs[i])), "conf": [hit[i][3]] + [s for lab, v, s in subs[i]]})
        used |= set(range(vline, last + 1))
        for n in range(m, last + 1): raw.append(f"page {page} line {n}: " + "   ".join(f"[x={x:.0f}] {t}" for x, w, t, s in lines[n - 1]))
    return cards, used, raw

# COMMAND ----------

# STEP 3 - read both PDFs (about 1 minute each)
import pypdfium2 as pdfium, difflib, datetime
from rapidocr_onnxruntime import RapidOCR
print("Compare version 2 (extract rules = version 13)")
SCALE, LOW_CONF = 3, 0.85
_ocr = RapidOCR()

def read_lines(path):
    doc, out = pdfium.PdfDocument(path), []
    for i in range(len(doc)):
        img = doc[i].render(scale=SCALE).to_numpy()
        try: result = _ocr(img, use_cls=False)[0]
        except TypeError: result = _ocr(img)[0]
        out.append(to_lines(result))
    return out

def records(all_lines):
    """lines of every page -> list of records: table rows (with column headers) and KPI cards"""
    recs = []
    for i, lines in enumerate(all_lines, 1):
        page_rows = use_headers(rows_from_lines(lines, i), lines)
        cards, used, raw = kpi_cards(lines, i)
        for r in [r for r in page_rows if r["Line"] not in used] + cards:
            one = bool(r["Name"]) and re.fullmatch(r"[A-Za-z]\s?\d*", r["Name"].strip()) is not None
            kind = r.get("Kind") or ("Table row" if r["Name"] and len(r["vals"]) >= 2 and not one and r["Columns"] else None)
            if not kind: continue
            cols = r["Columns"].split(" | "); grp = r["Group"].split(" | ") if r["Group"] else [""] * len(cols)
            recs.append({"page": i, "kind": kind, "name": r["Name"], "vals": list(r["vals"]), "conf": list(r["conf"]),
                         "labels": [(g + " / " if g else "") + c for g, c in zip(grp + [""] * len(cols), cols)]})
    return recs

lines_a = read_lines(PDF_A); A = records(lines_a)
lines_b = read_lines(PDF_B); B = records(lines_b)
for nm, R in ((NAME_A, A), (NAME_B, B)):
    print(f"{nm}: {sum(r['kind']=='Table row' for r in R)} table rows, {sum(r['kind']=='KPI card' for r in R)} KPI cards, {sum(len(r['vals']) for r in R)} numbers")

# COMMAND ----------

# STEP 4 - pair the same row in both PDFs and compare (nothing to change)
def key(t): return re.sub(r"[^a-z0-9%$]", "", str(t).lower())
def lkey(t): return re.sub(r"[^a-z%$]", "", str(t).lower())                      # labels: 'Week 43' and 'Week' are the same column
def canon(v): return re.sub(r"[\s,$Δ]|pts", "", str(v)).upper()                 # '$9.9M' = '9.9M', '2.9 Δ' = '2.9 pts' = '2.9'
def same(a, b): return canon(a) == canon(b)

def align(ra, rb):
    """which value of A goes with which value of B. First by column name (so a different column order is fine), then leftovers in order."""
    la = [lkey(x) for x in ra["labels"]]; lb = [lkey(x) for x in rb["labels"]]
    def numbered(ls):
        seen, out = {}, []
        for l in ls: seen[l] = seen.get(l, 0) + 1; out.append((l, seen[l]))
        return out
    na, nb = numbered(la), numbered(lb)
    common = [k for k in na if k in nb and k[0] and "headernotread" not in k[0]]
    if len(ra["vals"]) == len(rb["vals"]) and len(common) < 0.5 * len(na): return [(i, i) for i in range(len(na))], "by position"
    pairs = [(na.index(k), nb.index(k)) for k in common]
    ua = [i for i in range(len(na)) if i not in [p[0] for p in pairs]]; ub = [j for j in range(len(nb)) if j not in [p[1] for p in pairs]]
    pairs += list(zip(ua, ub))
    how = "by column name" if len(common) == len(na) == len(nb) else "by column name, rest in order"
    return sorted(pairs), how

def score(ra, rb):
    pairs, how = align(ra, rb)
    return sum(same(ra["vals"][i], rb["vals"][j]) for i, j in pairs)

def pair_all(A, B):
    done_a, done_b, out = set(), set(), []
    def take(cands, how):
        for sc, i, j in sorted(cands, reverse=True):
            if i in done_a or j in done_b: continue
            done_a.add(i); done_b.add(j); out.append((i, j, how))
    same_kind = lambda i, j: A[i]["kind"] == B[j]["kind"]
    # 1. same name (spaces and dots ignored). If a name appears in several tables, the pair whose numbers agree most wins.
    take([(score(A[i], B[j]) - 0.01 * abs(len(A[i]["vals"]) - len(B[j]["vals"])), i, j) for i in range(len(A)) for j in range(len(B))
          if same_kind(i, j) and key(A[i]["name"]) == key(B[j]["name"])], "same name")
    # 2. almost the same name, and at least half of the numbers agree
    c = []
    for i in range(len(A)):
        for j in range(len(B)):
            if i in done_a or j in done_b or not same_kind(i, j): continue
            ka, kb = key(A[i]["name"]), key(B[j]["name"])
            close = difflib.SequenceMatcher(None, ka, kb).ratio() >= 0.75 or (min(len(ka), len(kb)) >= 5 and (ka in kb or kb in ka))
            sc = score(A[i], B[j])
            if close and sc >= 0.5 * min(len(A[i]["vals"]), len(B[j]["vals"])): c.append((sc, i, j))
    take(c, "similar name")
    # 3. different name, but same number of values and almost all of them agree
    c = []
    for i in range(len(A)):
        for j in range(len(B)):
            if i in done_a or j in done_b or not same_kind(i, j): continue
            n = len(A[i]["vals"])
            if n >= 3 and n == len(B[j]["vals"]) and score(A[i], B[j]) >= 0.8 * n: c.append((score(A[i], B[j]), i, j))
    take(c, "names differ - paired by values")
    return out, [i for i in range(len(A)) if i not in done_a], [j for j in range(len(B)) if j not in done_b]

pairs, only_a, only_b = pair_all(A, B)
cells = []
for i, j, how in pairs:
    ra, rb = A[i], B[j]; al, ahow = align(ra, rb)
    for x, y in al:
        va, vb = ra["vals"][x], rb["vals"][y]; cf = min(ra["conf"][x], rb["conf"][y])
        if same(va, vb): res = "Match" if str(va).replace(" ", "") == str(vb).replace(" ", "") else "Match – style only"
        elif cf < LOW_CONF: res = "Check manually"
        else: res = "No match"
        cells.append({"Kind": ra["kind"], "Row": ra["name"], "Column": ra["labels"][x], f"{NAME_A}": va, f"{NAME_B}": vb, "Match?": res,
                      f"{NAME_A} page": ra["page"], f"{NAME_B} page": rb["page"], f"{NAME_B} row name": rb["name"], "Paired": how, "Columns lined up": ahow, "Confidence": round(cf, 2)})
    if len(ra["vals"]) != len(rb["vals"]):
        cells.append({"Kind": ra["kind"], "Row": ra["name"], "Column": "(number of values)", f"{NAME_A}": len(ra["vals"]), f"{NAME_B}": len(rb["vals"]), "Match?": "Check manually",
                      f"{NAME_A} page": ra["page"], f"{NAME_B} page": rb["page"], f"{NAME_B} row name": rb["name"], "Paired": how, "Columns lined up": ahow, "Confidence": None})
res = pd.DataFrame(cells)
unpaired = pd.DataFrame([{"Only in": NAME_A, "Page": A[i]["page"], "Kind": A[i]["kind"], "Row": A[i]["name"], "Values": "  ".join(map(str, A[i]["vals"]))} for i in only_a] +
                        [{"Only in": NAME_B, "Page": B[j]["page"], "Kind": B[j]["kind"], "Row": B[j]["name"], "Values": "  ".join(map(str, B[j]["vals"]))} for j in only_b],
                        columns=["Only in", "Page", "Kind", "Row", "Values"])

# COMMAND ----------

# STEP 5 - the result
n = len(res); cnt = res["Match?"].value_counts().to_dict() if n else {}
ok = cnt.get("Match", 0) + cnt.get("Match – style only", 0)
print(f"Rows paired: {len(pairs)}   |   rows not paired: {len(only_a)} only in {NAME_A}, {len(only_b)} only in {NAME_B}")
print(f"Numbers compared: {n}   |   Match: {cnt.get('Match', 0)}   |   Style only: {cnt.get('Match – style only', 0)}   |   No match: {cnt.get('No match', 0)}   |   Check manually: {cnt.get('Check manually', 0)}")
if n: print(f"Match %: {ok / n * 100:.1f}%")
print(pd.Series([h for i, j, h in pairs]).value_counts().to_string())

# COMMAND ----------

# STEP 6 - the numbers that differ, or need a look
diff = res[res["Match?"].isin(["No match", "Check manually"])] if n else res
if len(diff): display(diff[["Kind", "Row", "Column", NAME_A, NAME_B, "Match?", f"{NAME_A} page", f"{NAME_B} page", "Paired", "Confidence"]])
else: print("No differences.")

# COMMAND ----------

# STEP 7 - rows found in only one PDF (could not be paired)
if len(unpaired): display(unpaired)
else: print("Every row was paired.")

# COMMAND ----------

# STEP 8 - save one Excel
out = f"{OUT_DIR}/PDF_compare_{datetime.date.today().isoformat()}.xlsx"
with pd.ExcelWriter(out, engine="openpyxl") as xl:
    pd.DataFrame([["Numbers compared", n], ["Match", cnt.get("Match", 0)], ["Match – style only", cnt.get("Match – style only", 0)], ["No match", cnt.get("No match", 0)],
                  ["Check manually", cnt.get("Check manually", 0)], ["Rows paired", len(pairs)], [f"Rows only in {NAME_A}", len(only_a)], [f"Rows only in {NAME_B}", len(only_b)]],
                 columns=["What", "Count"]).to_excel(xl, sheet_name="Summary", index=False)
    diff.to_excel(xl, sheet_name="Differences", index=False)
    res.to_excel(xl, sheet_name="All numbers", index=False)
    unpaired.to_excel(xl, sheet_name="Not paired", index=False)
print("Saved:", out)

# COMMAND ----------

# STEP 9 - chart: overall match (left) and match by page (right). Charts and maps of the report are not part of this - only tables and KPI cards.
import matplotlib.pyplot as plt
from matplotlib.patches import Patch
LAB = ["Match", "Match – style only", "No match", "Check manually"]
COL = ["#2E9E5B", "#E8A93B", "#D64545", "#9AA0A6"]
INK, MUTED = "#1A1A1A", "#6B7280"
if n:
    tot = [cnt.get(k, 0) for k in LAB]
    pg = f"{NAME_A} page"; pages = sorted(res[pg].unique())
    per = {p: [int((res[res[pg] == p]["Match?"] == k).sum()) for k in LAB] for p in pages}
    fig = plt.figure(figsize=(15, 7.6)); fig.patch.set_facecolor("white")
    gs = fig.add_gridspec(1, 2, width_ratios=[1, 1.25], left=0.02, right=0.97, top=0.74, bottom=0.30, wspace=0.12)
    ax = fig.add_subplot(gs[0, 0])
    ax.pie([v for v in tot if v], colors=[c for c, v in zip(COL, tot) if v], startangle=90, counterclock=False, wedgeprops=dict(width=0.34, edgecolor="white", linewidth=3))
    ax.text(0, 0, f"{ok / n * 100:.1f}%", ha="center", va="center", fontsize=38, fontweight="bold", color=INK)
    ax.set_title("Overall", fontsize=15, fontweight="bold", color=INK, pad=10)
    ax.text(0, -1.20, f"{tot[0]} match · {tot[1]} style only · {tot[2]} no match · {tot[3]} to check", ha="center", va="top", fontsize=12, color=MUTED)
    ax.text(0, -1.38, f"{n} numbers compared", ha="center", va="top", fontsize=11, color=MUTED)
    bx = fig.add_subplot(gs[0, 1])
    for xi, p in enumerate(pages):
        v = per[p]; m = sum(v); bottom = 0
        for val, col in zip(v, COL):
            h = val / m * 100
            if h > 0: bx.bar(xi, h, bottom=bottom, color=col, width=0.6, edgecolor="white", linewidth=2)
            bottom += h
        bx.text(xi, 102, f"{(v[0] + v[1]) / m * 100:.1f}%", ha="center", va="bottom", fontsize=14, fontweight="bold", color=INK)
        bx.text(xi, -4, f"Page {p}", ha="center", va="top", fontsize=12, color=INK)
        bx.text(xi, -12, f"{v[0]} match\n{v[1]} style only\n{v[2]} no match\n{v[3]} to check", ha="center", va="top", fontsize=9.5, color=MUTED, linespacing=1.4)
    bx.set_xlim(-0.6, len(pages) - 0.4); bx.set_ylim(0, 100); bx.axis("off")
    bx.set_title(f"By page of the {NAME_A} PDF", fontsize=15, fontweight="bold", color=INK, pad=34)
    fig.legend(handles=[Patch(color=c, label=l) for c, l in zip(COL, LAB)], loc="lower right", bbox_to_anchor=(0.97, 0.02), frameon=False, fontsize=12, labelcolor=INK, ncol=4)
    fig.text(0.03, 0.93, f"{NAME_A} vs {NAME_B} – automated PDF comparison", fontsize=20, fontweight="bold", color=INK)
    fig.text(0.03, 0.875, f"Run on {datetime.datetime.now():%b %d, %Y, %I:%M %p}  ·  tables and KPI cards only (charts and maps are not compared)", fontsize=13, color=MUTED)
    fig.text(0.03, 0.03, f"{len(only_a) + len(only_b)} rows could not be paired; see the Excel.", fontsize=10, color=MUTED)
    chart_file = f"{OUT_DIR}/PDF_compare_chart_{datetime.date.today().isoformat()}.png"
    plt.savefig(chart_file, dpi=140); plt.show(); print("Saved:", chart_file)

# COMMAND ----------

# STEP 10 - layout check for the second PDF (prints where the text sits on the page, for the rows that went wrong)
def show_b(name, page, up=4, parts=12):
    L = lines_b[page - 1]
    for r in use_headers(rows_from_lines(L, page), L):
        if key(r["Name"]) == key(name):
            print(f"=== page {page} '{r['Name']}': kept {len(r['vals'])} | cols: {r['Columns']} | group: {r['Group']} | left out: {r['Left out']}")
            for k in range(max(1, r["Line"] - up), r["Line"] + 1):
                print(f"  line {k}: " + "  ".join(f"[{x:.0f},{w:.0f}] {t}" for x, w, t, s in L[k - 1][:parts]))
            return
if n:
    a = res[res["Column"] == "(number of values)"]
    if len(a): show_b(a.iloc[0][f"{NAME_B} row name"], int(a.iloc[0][f"{NAME_B} page"]))
    b = res[res["Match?"] == "No match"]
    if len(b):
        top = b.groupby([f"{NAME_B} row name", f"{NAME_B} page"]).size().idxmax(); show_b(top[0], int(top[1]))
for pg, L in enumerate(lines_b, 1):
    hit = [k for k, ln in enumerate(L) if sum(bool(vs_label(_clean(t)) or VALNAME.match(_clean(t))) for x, w, t, s in ln) >= 3]
    for k in sorted({j for h in hit[:1] for j in range(max(0, h - 3), h + 1)}):
        print(f"KPI page {pg} line {k+1}: " + "  ".join(f"[{x:.0f},{w:.0f}] {t}" for x, w, t, s in L[k][:14]))