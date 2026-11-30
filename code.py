for _, r in metrics[(metrics["Page"] == metrics[metrics["Left out"] != ""]["Page"].min()) & (metrics["Left out"] != "")].head(2).iterrows():
    L = all_lines[int(r["Page"]) - 1]; n = int(r["Line"])
    print(f"=== page {r['Page']} row '{r['Name']}'  left out: {r['Left out']}")
    for k in range(max(1, n - 6), n + 1):
        print(f"  line {k}: " + "   ".join(f"[x={x:.0f} w={w:.0f}] {t}" for x, w, t, s in L[k - 1][-7:]))