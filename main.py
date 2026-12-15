import os

ENTRY = """PAID-BY-CUSTOMER RANKING (Excel 365)
Paste in E2; it spills live:
=IFERROR(LET(c,UNIQUE(FILTER(A2:A1000,(A2:A1000<>"")*(B2:B1000="Paid"))),t,MAP(c,LAMBDA(x,SUMIFS(C2:C1000,A2:A1000,x,B2:B1000,"Paid"))),SORT(HSTACK(c,t),{2,1},{-1,1})),"No paid rows")
c = each paid customer once; t = their Paid total. Total desc, ties A-Z; Pending excluded, Paid refunds (negative C) subtract.

Example A:C (Customer|Status|Amount):
Ana|Paid|120
Ben|Paid|80
Ana|Paid|30
Ana|Pending|999
Ben|Paid|20
Cia|Pending|50
Spills E:F (999/Cia excluded):
Ana|150
Ben|100

Use on each fresh order export (rows 2-1000): paste over A:C and it re-ranks itself — no pivot refresh, dragged SUMIF, or manual monthly sort.

Fixes:
- #SPILL!: clear below/right of E2.
- Total low: text amounts ignored — select C, Text to Columns > Finish.
- Customer twice: trailing space ("Ana ") — TRIM A on import.
- #NAME?: Microsoft 365 only, not Sheets/old Excel; semicolon locales swap , for ;
- Past row 1000: widen all three ranges together."""

def main():
    out_dir = os.environ.get("MAKEFUN_OUTPUT_DIR", "/output")
    os.makedirs(out_dir, exist_ok=True)
    with open(os.path.join(out_dir, "entry.txt"), "w", encoding="utf-8") as f:
        f.write(ENTRY + "\n")

if __name__ == "__main__":
    main()
