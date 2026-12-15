"""Entry for make.fun bounty: One Spreadsheet Formula That Saves an Hour.

Writes one text (a reusable Excel 365 formula guide) to entry.txt in
$MAKEFUN_OUTPUT_DIR (default /output), falling back to output/entry.txt
beside this file only if that write fails with OSError.
"""

import os

ENTRY = """One cell that counts every name for you (Excel 365)

FORMULA - paste in C2, list in A2:A1000:
=LET(x,FILTER(A2:A1000,A2:A1000<>""),u,SORT(UNIQUE(x)),HSTACK(u,COUNTIF(x,u)))
It drops blanks, sorts each distinct value A-Z, and counts it - all live.

EXAMPLE - A2:A8 holds: ana, bo, ana, (blank), cy, bo, ana
C2 spills:
ana | 3
bo | 2
cy | 1

WHEN TO USE: sign-up, order or SKU lists needing live counts per item -
no deduping by hand, no COUNTIF dragged down hundreds of rows, and no
pivot table to refresh every time new rows land.

ERROR CHECKLIST:
- #SPILL! cells below/right of C2 are not empty - clear them to spill.
- #CALC! column A is all blank or the range is wrong - check A2:A1000.
- Same name twice: trailing spaces ("ana ") differ - clean the source.
- Counts freeze: list passed row 1000 - extend both ranges together.
- #NAME? older Excel lacks LET/HSTACK - use Excel 365 or web Excel.
"""


def main() -> None:
    out_dir = os.environ.get("MAKEFUN_OUTPUT_DIR", "/output")
    try:
        os.makedirs(out_dir, exist_ok=True)
        with open(os.path.join(out_dir, "entry.txt"), "w", encoding="utf-8") as f:
            f.write(ENTRY)
    except OSError:
        fallback_dir = os.path.join(
            os.path.dirname(os.path.abspath(__file__)), "output"
        )
        os.makedirs(fallback_dir, exist_ok=True)
        with open(os.path.join(fallback_dir, "entry.txt"), "w", encoding="utf-8") as f:
            f.write(ENTRY)


if __name__ == "__main__":
    main()
