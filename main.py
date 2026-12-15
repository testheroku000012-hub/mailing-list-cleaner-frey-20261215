"""Write the missing-invoice formula guide to /output/entry.txt.

One reusable Excel 365 formula, a tiny worked example, a when-to-use
line and an error checklist, inside the 1000-character gate.
"""

ENTRY = """THE MISSING-INVOICE FINDER (Excel 365)
Paste in C2; invoice numbers in column A:
=IFERROR(LET(s,SEQUENCE(MAX(A:A)-MIN(A:A)+1,1,MIN(A:A)),FILTER(s,ISNA(MATCH(s,A:A,0)))),"No gaps — sequence complete")
Example
A2:A6: 101, 102, 104, 104, 107
C2 spills: 103, 105, 106
Use it at month-end: instead of eyeballing 10,000 invoice, receipt or ticket numbers for gaps, get only the missing ones — the audit list in seconds.
Error checklist
• Text numbers lie: "104" stored as text is ignored by MAX, MIN and MATCH, so 104 reports missing. Convert the column to numbers first.
• IDs aren't numbers: INV-104 or 00104 won't work — leading zeros collapse. Plain whole numbers only.
• One stray huge value (a date pasted into A) makes SEQUENCE enormous and the spill fails. Sanity-check MAX(A:A) first.
• #SPILL! means cells below C2 aren't empty. Blanks and duplicates in A are harmless."""


import os


def main() -> None:
    # Deterministic output, comfortably inside the 1-1000 character gate.
    assert 1 <= len(ENTRY) <= 1000
    os.makedirs("/output", exist_ok=True)
    with open("/output/entry.txt", "w", encoding="utf-8") as handle:
        handle.write(ENTRY + "\n")


if __name__ == "__main__":
    main()
