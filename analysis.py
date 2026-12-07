import hashlib
import os
import shutil
from collections import Counter
from contextlib import closing
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageFont
from study_io import RAW, ROOT, SLUG, database, publish, query, website

FIELDS = ("InvoiceNo", "StockCode", "Description", "Quantity", "InvoiceDate", "UnitPrice", "CustomerID", "Country")
CLEAN = ("Source row", *FIELDS, "Treatment", "Signed line cents")


def append(sheet, values):
    # Keep source text literal even when a description starts with '='.
    cells = []
    for value in values:
        cell = WriteOnlyCell(sheet, value=value)
        if isinstance(value, str):
            cell.data_type = "s"
        cells.append(cell)
    sheet.append(cells)


def preview(path, title, rows):
    image = Image.new("RGB", (1120, 420), "#ffffff")
    draw = ImageDraw.Draw(image)
    try:
        font = ImageFont.truetype("DejaVuSans.ttf", 18)
    except OSError:
        font = ImageFont.load_default(size=18)
    draw.text((18, 14), title, fill="#16495a", font=font)
    widths = (126, 135, 410, 90, 150, 170)
    for i, row in enumerate(rows):
        y = 60 + 42*i
        draw.rectangle((10, y, 1110, y+40), fill="#174a60" if i == 0 else ("#edf5f5" if i%2 else "white"))
        x = 16
        for value, width in zip(row, widths):
            label = "" if value is None else str(value)
            while label and draw.textlength(label, font=font) > width-12:
                label = label[:-1]
            draw.text((x,y+8), label, font=font, fill="white" if i == 0 else "#173847")
            x += width
    for quality in (80, 65, 50):
        image.save(path, "WEBP", quality=quality)
        if path.stat().st_size < 120000:
            return
    raise ValueError("Preview exceeds 120 KB")


def summary_workbook(full_path, summary_path):
    summary = Workbook()
    summary.remove(summary.active)
    with closing(load_workbook(full_path, read_only=True, data_only=True)) as full:
        for title in ("Reconciliation", "Source"):
            target = summary.create_sheet(title)
            for row in full[title].values:
                target.append(row)
            for i, width in enumerate((43, 68, 23), start=1):
                target.column_dimensions[get_column_letter(i)].width = width
            target.freeze_panes = "A2"
    summary.save(summary_path)
    if summary_path.stat().st_size >= 5_000_000:
        raise ValueError("Summary workbook exceeds the publication budget")


def run(tmp):
    book = Workbook(write_only=True)
    clean = book.create_sheet("OrderLines")
    repeats = book.create_sheet("ExactRepeats")
    for sheet in (clean, repeats):
        sheet.freeze_panes = "C2"
        for index, width in enumerate((13, 16, 18, 48, 12, 22, 13, 16, 20, 24, 20), start=1):
            sheet.column_dimensions[get_column_letter(index)].width = width
        append(sheet, CLEAN)
    seen = set()
    examples = {}
    counts, totals = Counter(), Counter()
    source_cents = source_rows = blanks = 0
    with closing(load_workbook(RAW/"Online Retail.xlsx", read_only=True, data_only=True)) as source:
        rows = source.active.values
        keys = next(rows)
        indices = [keys.index(k) for k in FIELDS]
        for row_id, row in enumerate(rows, start=2):
            raw = tuple(row[i] for i in indices)
            invoice, stock, description, qty, day, price, customer, country = raw
            cents = int((Decimal(str(price))*qty*100).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
            source_rows += 1
            source_cents += cents
            invoice = str(invoice).strip()
            if raw in seen:
                treatment = "Exact repeat"
            elif invoice.upper().startswith("C"):
                treatment = "Cancellation"
            elif qty < 0:
                treatment = "Negative quantity"
            elif cents < 0:
                treatment = "Negative value"
            else:
                treatment = "Sale or zero value"
            seen.add(raw)
            counts[treatment] += 1
            totals[treatment] += cents
            customer = str(customer).strip() if customer is not None else ""
            blanks += int(not customer)
            desc = " ".join(str(description or "").split())
            target = repeats if treatment == "Exact repeat" else clean
            append(target, (row_id, invoice, str(stock).strip(), desc, qty, day, price,
                            customer or None, str(country or "").strip(), treatment, cents))
            issue = treatment
            if treatment == "Sale or zero value":
                issue = "Missing customer" if not customer else ("Description" if desc != description else "Sale")
            if issue not in examples:
                examples[issue] = ((row_id, raw[0], description, qty, raw[6], price),
                                   (row_id, invoice, desc, qty, treatment, cents))
    with closing(database(tmp)) as db:
        db.execute("CREATE TABLE summary(treatment TEXT, lines INTEGER, cents INTEGER)")
        db.executemany("INSERT INTO summary VALUES (?,?,?)", ((k, counts[k], v) for k,v in totals.items()))
        groups = query(db)
    delta = source_cents - sum(r["cents"] for r in groups)
    if not source_rows or delta or sum(counts.values()) != source_rows:
        raise ValueError("Source reconciliation failed")
    recon = book.create_sheet("Reconciliation")
    recon.column_dimensions["A"].width = 34
    recon.column_dimensions["C"].width = 21
    append(recon, ("Treatment", "Lines", "Signed GBP cents"))
    for r in groups:
        append(recon, tuple(r))
    repeat = "Exact repeat"
    for values in (("Clean ledger",source_rows-counts[repeat],source_cents-totals[repeat]),
                   ("Source including exact repeats",source_rows,source_cents), ("Difference",0,delta)):
        append(recon, values)
    credit = book.create_sheet("Source")
    append(credit, ("Online Retail", "Daqing Chen, UCI Machine Learning Repository"))
    append(credit, ("Dataset", "https://archive.ics.uci.edu/dataset/352/online+retail"))
    append(credit, ("Creative Commons Attribution 4.0 International", "https://creativecommons.org/licenses/by/4.0/"))
    append(credit, ("Changes", "Normalized descriptions, classified signed ledger and isolated exact repeat lines."))
    local = ROOT / "data" / "derived"
    local.mkdir(parents=True, exist_ok=True)
    full = local / "cleaned-full.xlsx"
    with TemporaryDirectory(dir=local) as staging:
        staged = Path(staging) / full.name
        book.save(staged)
        summary_workbook(staged, tmp/"summary.xlsx")
        os.replace(staged, full)
    preview(tmp/"before.webp", "Source workbook", [("Row","Invoice","Description","Quantity","Customer ID","Unit price"),
                                                    *(v[0] for v in examples.values())])
    preview(tmp/"after.webp", "Cleaned and classified lines", [("Row","Invoice","Description","Quantity","Treatment","Signed cents"),
                                                               *(v[1] for v in examples.values())])
    folder = website()/"public"/"case-studies"/SLUG
    folder.mkdir(parents=True,exist_ok=True)
    assets = {}
    for name in ("summary.xlsx","before.webp","after.webp"):
        path = tmp/name
        with path.open("rb") as stream:
            digest = hashlib.sha256()
            for chunk in iter(lambda: stream.read(1024*1024), b""):
                digest.update(chunk)
        filename = f"{path.stem}-{digest.hexdigest()[:12]}{path.suffix}"
        with TemporaryDirectory(dir=folder) as staging:
            staged = Path(staging)/filename
            shutil.copyfile(path, staged)
            os.replace(staged, folder/filename)
        assets["model" if name == "summary.xlsx" else path.stem] = f"/case-studies/{SLUG}/{filename}"
    publish([("Source rows",f"{source_rows:,}"),("Exact repeats isolated",f"{counts[repeat]:,}"),
             ("Reconciliation difference",f"{delta} cents")],
            dict(kind="bar",labels=[r["treatment"] for r in groups],unit=" GBP",
                 series=[dict(name="Signed line value",values=[r["cents"]/100 for r in groups])]),
            [f"Review the {counts[repeat]:,} exact repeats before deciding whether they are legitimate purchases.",
             f"Keep the {blanks:,} source lines without a customer ID in financial reconciliation.",
             f"Use the signed source total of GBP {source_cents/100:,.2f} to check future transformations."],assets=assets)


if __name__ == "__main__":
    with TemporaryDirectory() as folder:
        run(Path(folder))
