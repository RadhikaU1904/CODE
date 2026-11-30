# Databricks notebook source
# MAGIC %md
# MAGIC # Test: read the Power BI PDF as a picture (OCR), no manual list
# MAGIC Same idea as pdf_extract_any, but the page is read like a photo. Only reads the PDF and saves one Excel in your folder.

# COMMAND ----------

# MAGIC %pip install pypdfium2 rapidocr-onnxruntime openpyxl

# COMMAND ----------

# STEP 1 - the only thing you change
PDF_PATH = "/Workspace/Users/your.name/powerbi.pdf"
OUT_DIR  = "."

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
            cols = sorted(h for h in heads[m] if 1 <= sum(above(h, p) for p in known) <= 2)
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

# STEP 3 - read every page as a picture
print("Code version 12: tables with column headers + KPI cards")
import pypdfium2 as pdfium
from rapidocr_onnxruntime import RapidOCR
ocr, doc, SCALE = RapidOCR(), pdfium.PdfDocument(PDF_PATH), 3
rows, all_lines, kpi_raw = [], [], []
for i in range(len(doc)):
    img = doc[i].render(scale=SCALE).to_numpy()
    try: result = ocr(img, use_cls=False)[0]
    except TypeError: result = ocr(img)[0]
    lines = to_lines(result)
    all_lines.append(lines)
    page_rows = use_headers(rows_from_lines(lines, i + 1), lines)
    cards, used, raw = kpi_cards(lines, i + 1); kpi_raw += raw
    rows += [r for r in page_rows if r["Line"] not in used] + cards          # the lines of a KPI block are read as cards, not as rows
width = max((len(r["vals"]) for r in rows), default=0)
for r in rows:
    v, c = r.pop("vals"), r.pop("conf"); r.pop("pos"); r.pop("name_end", None)
    r["How many"] = len(v); r["Lowest confidence"] = round(min(c), 2) if c else None
    one_letter = bool(r["Name"]) and re.fullmatch(r"[A-Za-z]\s?\d*", r["Name"].strip()) is not None    # map labels like 'R 52' or 'R56' are not metrics
    named = bool(r["Name"]) and len(v) >= 2 and not one_letter
    # a real table row sits under column headers. Charts and maps have no column headers, so they never become table rows.
    r["Kind"] = r.get("Kind") or ("Table row" if named and r["Columns"] else ("No header found - check" if named else ("Text only" if not v else "Chart / map / other number")))
    for k in range(width): r[f"Value {k+1}"] = v[k] if k < len(v) else ""
df = pd.DataFrame(rows)
metrics = df[df["Kind"] == "Table row"]
nohead = df[df["Kind"] == "No header found - check"]
kpis = df[df["Kind"] == "KPI card"]
print(f"Pages read: {len(doc)}   |   table rows: {len(metrics)}  with {int(metrics['How many'].sum())} numbers   |   KPI cards: {len(kpis)}  with {int(kpis['How many'].sum())} numbers   |   rows with no header found: {len(nohead)}   |   chart / map / other numbers: {int(df[df['Kind']=='Chart / map / other number']['How many'].sum())}")
print(f"rows where numbers outside the table columns were left out: {(metrics['Left out'] != '').sum()}")
print(metrics.groupby("Page").agg(Rows=("Name", "size"), Numbers=("How many", "sum")).to_string())

# COMMAND ----------

# STEP 4 - look at one page (change the number)
SHOW_PAGE = 1
if len(metrics[metrics["Page"] == SHOW_PAGE]): display(metrics[metrics["Page"] == SHOW_PAGE])
else: print("No table rows on this page.")

# COMMAND ----------

# STEP 4a - KPI cards: card title, its big number, and the small numbers under it (the Columns field says what each value is)
if len(kpis): display(kpis[["Page", "Name", "Columns"] + [c for c in kpis.columns if c.startswith("Value")][:5]])
else: print("No KPI cards found in this PDF.")
print("Raw text of the KPI lines, for checking:"); print("\n".join(kpi_raw))

# COMMAND ----------

# STEP 4b - rows that look like a table row but have no column header above them (chart legends, or a table the code could not read)
if len(nohead): display(nohead[["Page", "Line", "Name", "How many", "Value 1", "Value 2"]])
else: print("None. Every table row has a column header.")

# COMMAND ----------

# STEP 4c - for every row with no header found: the row's own line and the lines above it, with positions (this shows why)
for _, r in nohead.head(6).iterrows():
    L = all_lines[int(r["Page"]) - 1]; n = int(r["Line"])
    print(f"=== page {r['Page']}  row '{r['Name']}'")
    for k in range(max(1, n - 4), n + 1):
        print(f"   line {k}: " + "   ".join(f"[x={x:.0f} w={w:.0f}] {t}" for x, w, t, s in L[k - 1]))

# COMMAND ----------

# STEP 5 - the names that were jumbled in text mode: how does the picture read them?
for word in ["Total", "Deflation", "Lenses", "New Rx", "Rx Merch", "Rx Visits", "Vision NPS", "Vision Units"]:
    hit = df[df["Kind"].isin(["Table row", "No header found - check"])]; hit = hit[hit["Name"].str.replace(" ", "").str.contains(word.replace(" ", ""), case=False, regex=False)]
    print(f"--- {word}: {len(hit)} row(s)")
    for _, r in hit.iterrows():
        print(f"   page {r['Page']}: {r['Name']!r}  ->  {r['Value 1']}, {r['Value 2']}  ({r['How many']} numbers)")
        if r["Columns"]: print(f"        columns: {r['Columns']}")
        if r["Group"]: print(f"        group:   {r['Group']}")
        if r["Left out"]: print(f"        left out: {r['Left out']}")

# COMMAND ----------

# STEP 6 - save
out = f"{OUT_DIR}/PDF_extract_OCR_{datetime.date.today().isoformat()}.xlsx"
with pd.ExcelWriter(out, engine="openpyxl") as xl:
    metrics.to_excel(xl, sheet_name="Table rows", index=False)
    kpis.to_excel(xl, sheet_name="KPI cards", index=False)
    df[~df["Kind"].isin(["Table row", "KPI card"])].to_excel(xl, sheet_name="Everything else", index=False)
print("Saved:", out)