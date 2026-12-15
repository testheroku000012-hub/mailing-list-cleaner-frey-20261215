"""Write the mailing-list cleaner formula guide to /output/entry.txt.

One reusable Excel 365 formula, a tiny worked example, a when-to-use
line and an error checklist, inside the 1000-character gate.
"""

ENTRY = """THE ONE-CELL MAILING-LIST CLEANER (Excel 365)
Paste in C2; messy sign-up emails in A2:A100000:
=IFERROR(SORT(UNIQUE(LOWER(TRIM(SUBSTITUTE(FILTER(A2:A100000,TRIM(SUBSTITUTE(A2:A100000,CHAR(160)," "))<>""),CHAR(160)," "))))),"No emails yet")
Example
A2:A6: " Ana@X.com ", ana@x.com, BOB@x.com, (blank), ana@x.com
C2 spills: ana@x.com, bob@x.com
Use it before a mail merge: a 5,000-row sign-up export becomes one clean, sorted, de-duplicated list — nobody gets emailed twice.
Error checklist
• Invisible spaces: web pastes carry non-breaking spaces TRIM can't remove; SUBSTITUTE(...,CHAR(160)," ") in the formula already kills them.
• Plus-addresses stay distinct: ana+news@x.com and ana@x.com both survive — delete plus-tags first if they count as one person.
• Typos survive too: ana@gmial.com won't merge with ana@gmail.com; sorting parks near-twins side by side to spot.
• #SPILL! means cells below C2 aren't empty. Commas stuck to addresses from a CSV paste must be stripped first."""


import os


def main() -> None:
    # Deterministic output, comfortably inside the 1-1000 character gate.
    assert 1 <= len(ENTRY) <= 1000
    os.makedirs("/output", exist_ok=True)
    with open("/output/entry.txt", "w", encoding="utf-8") as handle:
        handle.write(ENTRY + "\n")


if __name__ == "__main__":
    main()
