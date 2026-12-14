with pdfplumber.open(PBI_PDF) as pdf:
    page = pdf.pages[1]                      # Power BI page 2 = Category & Operations
    words = page.extract_words()
    for w in words:
        if "pend" in w["text"].lower() or "valid" in w["text"].lower():
            print(repr(w["text"]), "x", round(w["x0"]), "-", round(w["x1"]), " y", round(w["top"]))
    print("rects:", len(page.rects), "curves:", len(page.curves), "images:", len(page.images))
print([ (b["page"], b["how"], [n for n, _ in b["lines"]]) for b in PENDING ])