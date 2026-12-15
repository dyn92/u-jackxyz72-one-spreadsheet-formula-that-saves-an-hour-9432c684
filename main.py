import os

ENTRY = """PAID-BY-CUSTOMER RANKING (Excel 365)
Paste in E2; it spills live:
=IFERROR(LET(c,UNIQUE(FILTER(A2:A1000,(A2:A1000<>"")*(B2:B1000="Paid"))),t,MAP(c,LAMBDA(x,SUMIFS(C2:C1000,A2:A1000,x,B2:B1000,"Paid"))),SORT(HSTACK(c,t),2,-1)),"No paid rows")
c = paid customers once each; t = paid totals, sorted desc.

Example (Customer|Status|Amount):
Ana|Paid|120
Ben|Paid|80
Ana|Paid|30
Ana|Pending|999
Ben|Paid|20
Cia|Pending|50
Result:
Ana|150
Ben|100

When to use: every fresh order export (rows 2-1000) — totals rebuild and re-sort themselves, replacing pivot refreshes, SUMIF dragged down hundreds of rows, and monthly manual sorting.

Error checklist:
- #SPILL!: clear cells below/right of E2.
- Total too low: text amounts ignored; convert C to numbers (Text to Columns>Finish).
- Customer split in two: trailing space ("Ana "); trim A on import.
- #NAME?: needs Microsoft 365, not Sheets/old Excel; semicolon locales swap , for ;
- Missing rows: past row 1000 — widen all three ranges together."""

def main():
    out_dir = os.environ.get("MAKEFUN_OUTPUT_DIR", "/output")
    os.makedirs(out_dir, exist_ok=True)
    with open(os.path.join(out_dir, "entry.txt"), "w", encoding="utf-8") as f:
        f.write(ENTRY + "\n")

if __name__ == "__main__":
    main()
