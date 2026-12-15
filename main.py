"""Write the spreadsheet-formula entry text to /output/entry.txt."""

ENTRY = """CLEAN A MESSY EMAIL LIST IN ONE CELL (Excel 365)
Paste in B2; it spills down:
=IFERROR(SORT(UNIQUE(TRIM(LOWER(FILTER(A2:A500,A2:A500<>""))))),"")
Drops blanks, trims spaces, lowercases, dedupes, sorts A-Z - no helper columns or Remove Duplicates.

Example, A2:A7 in -> B2:B4 out:
A: "  Ana@X.com " | "bob@x.com" | "ANA@x.com" | (blank) | " Cy@x.com" | "bob@x.com "
B: ana@x.com / bob@x.com / cy@x.com (one per row)

When to use: 200 signups or CRM rows land in A and you need one clean mailing list; it rebuilds itself as A changes.

Error checklist:
- #SPILL!: something sits below B2 - clear that column.
- Rows past 500 are silently ignored; widen both A2:A500 ranges.
- Start at A2, not A1, or the header joins the list.
- Numbers become text ("10" before "2", leading zeros lost): emails/names only, not numeric IDs.
- Non-breaking spaces from web pastes survive TRIM; a duplicate that won't merge needs retyping.
- Output is live, not editable per cell; Copy > Paste Values to freeze it."""


def main():
    try:
        with open("/output/entry.txt", "w", encoding="utf-8") as f:
            f.write(ENTRY)
    except OSError:
        with open("entry.txt", "w", encoding="utf-8") as f:
            f.write(ENTRY)
    print(ENTRY)
    print(f"[{len(ENTRY)} characters]")


if __name__ == "__main__":
    main()
