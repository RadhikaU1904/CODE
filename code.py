import pdfplumber

pbi_path = "PUT_POWER_BI_PDF_PATH_HERE"

# 1) Find every "Pending Validation" and print the words on the same line band
with pdfplumber.open(pbi_path) as pdf:
    for pno, page in enumerate(pdf.pages, 1):
        words = page.extract_words(extra_attrs=["non_stroking_color"])
        hits = [w for w in words if w["text"].lower().startswith("pending")]
        for h in hits:
            top, bottom = h["top"] - 25, h["bottom"] + 25   # rows just above/below the label
            band = [w for w in words if w["top"] >= top and w["bottom"] <= bottom]
            band.sort(key=lambda w: (round(w["top"]), w["x0"]))
            print(f"\n=== Page {pno}: 'Pending Validation' at y={h['top']:.0f} ===")
            for w in band:
                print(f"  y={w['top']:.0f}  {w['text']:<14} colour={w['non_stroking_color']}")

# 2) What the automation compared for those Vision rows
keys = "vision|aod|exam|warranty"
print("\n=== Automation results for Vision rows ===")
print(res[res["row"].str.lower().str.contains(keys, na=False)]
      [["tab", "table", "row", "column", "Databricks", "Power BI", "Match?"]]
      .to_string(index=False))