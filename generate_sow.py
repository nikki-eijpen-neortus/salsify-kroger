"""Fill the Kroger SOW template for one spreadsheet row, keeping all formatting.

Usage: python3 generate_sow.py template.docx row.json out_dir [today=YYYY-MM-DD]
row.json: {"Company Name": ..., "Project Size": ..., "Approved Start Date": "21-12-2026", ...}
Writes "<Company> - Kroger Syndication Setup In Salsify - Statement of Work.docx" (and .pdf) into out_dir.
"""
import datetime as dt
import json
import re
import subprocess
import sys
from pathlib import Path

import docx

MONTHS = ["January", "February", "March", "April", "May", "June", "July",
          "August", "September", "October", "November", "December"]


def parse_date(s):
    s = str(s).strip().split(" ")[0]
    for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Unrecognised date: {s!r}")


def fmt_date(d):
    return f"{MONTHS[d.month - 1]} {d.day}, {d.year}"


def norm(s):
    return re.sub(r"[^a-z0-9]", "", s.lower())


def price_for(skus):
    s = norm(skus)
    if s == "upto50":
        return "4,500.00"
    if s == "morethan50":
        return "5,500.00"
    raise ValueError(f"Unexpected 'Project Size' value: {skus!r}")


def build_values(row, today):
    approved = parse_date(row["Approved Start Date"])
    values = {norm(k): ("" if v is None else str(v).strip()) for k, v in row.items()}
    # Known header typo in the sheet: "Billling Email Address"
    if "billlingemailaddress" in values:
        values.setdefault("billingemailaddress", values["billlingemailaddress"])
    for k in list(values):
        if "date" in k and values[k]:
            try:
                values[k] = fmt_date(parse_date(values[k]))
            except ValueError:
                pass
    size = row.get("Project Size", row.get("Number of SKUs"))  # older sheets used "Number of SKUs"
    if size is None:
        raise KeyError("Column 'Project Size' not found in the row")
    price = price_for(size)
    values["approvedstartdate"] = fmt_date(approved)
    values["price"] = price
    values["todaysdate"] = fmt_date(today)
    values["enddate"] = fmt_date(approved + dt.timedelta(weeks=6))
    return values


PLACEHOLDER = re.compile(r"<<(.+?)>>|\{\{(.+?)\}\}")


def replace_in_paragraph(p, values, missing):
    while True:
        text = "".join(r.text for r in p.runs)
        m = PLACEHOLDER.search(text)
        if not m:
            return
        key = norm(m.group(1) or m.group(2))
        if key not in values:
            missing.add(m.group(0))
            # neutralise so the loop moves on; restore afterwards
            new = m.group(0).replace("<<", "\x00").replace("{{", "\x01")
        else:
            new = values[key]
        start, end = m.span()
        pos = 0
        first = True
        for r in p.runs:
            rs, re_ = pos, pos + len(r.text)
            pos = re_
            if re_ <= start or rs >= end:
                continue
            a, b = max(start, rs) - rs, min(end, re_) - rs
            if first:
                r.text = r.text[:a] + new + r.text[b:]
                first = False
            else:
                r.text = r.text[:a] + r.text[b:]


def all_paragraphs(d):
    def from_container(c):
        for p in c.paragraphs:
            yield p
        for t in c.tables:
            for row in t.rows:
                for cell in row.cells:
                    yield from from_container(cell)
    yield from from_container(d)
    for s in d.sections:
        for part in (s.header, s.footer, s.first_page_header, s.first_page_footer,
                     s.even_page_header, s.even_page_footer):
            yield from from_container(part)


def main():
    template, row_file, out_dir = sys.argv[1:4]
    today = parse_date(sys.argv[4]) if len(sys.argv) > 4 else dt.date.today()
    row = json.loads(Path(row_file).read_text(encoding="utf-8"))
    values = build_values(row, today)
    d = docx.Document(template)
    missing = set()
    seen = []  # keep element references so ids are never reused
    for p in all_paragraphs(d):
        if any(p._p is e for e in seen):
            continue
        seen.append(p._p)
        replace_in_paragraph(p, values, missing)
    for p in all_paragraphs(d):
        for r in p.runs:
            if "\x00" in r.text or "\x01" in r.text:
                r.text = r.text.replace("\x00", "<<").replace("\x01", "{{")
    company = row["Company Name"].strip()
    safe = re.sub(r'[\\/:*?"<>|]', "", company)
    name = f"{safe} - Kroger Syndication Setup In Salsify - Statement of Work"
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    docx_path = out / f"{name}.docx"
    d.save(docx_path)
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(out), str(docx_path)],
                   check=True, capture_output=True, timeout=180)
    print(json.dumps({"docx": str(docx_path), "pdf": str(out / f"{name}.pdf"),
                      "unfilled_placeholders": sorted(missing)}))


if __name__ == "__main__":
    main()
