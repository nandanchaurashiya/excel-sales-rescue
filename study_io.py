import csv
import json
import os
import sqlite3
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
RAW = ROOT / "data" / "raw"
SLUG = ROOT.name


def website():
    for base in ROOT.parents:
        for path in (base / "website", base):
            if (path / "src/pages/case-studies.astro").is_file():
                return path
    raise RuntimeError("Place this repository alongside the other studies under case-study-repos beside website.")


def records(filename):
    with (RAW / filename).open(encoding="utf-8-sig", newline="") as stream:
        yield from csv.DictReader(stream)


def database(folder):
    db = sqlite3.connect(Path(folder) / "work.sqlite")
    db.row_factory = sqlite3.Row
    return db


def query(db):
    return list(db.execute((ROOT / "sql/report.sql").read_text(encoding="utf-8")))


def publish(kpis, chart, recommendations, **extra):
    if not chart.get("labels") or len(recommendations) != 3:
        raise ValueError("No publishable result. Check input coverage.")
    result = dict(sample=False, kpis=[dict(label=k, value=v) for k, v in kpis],
                  chart=chart, recommendations=recommendations, **extra)
    target = website() / "src/data/case-studies" / (SLUG + ".json")
    target.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", dir=target.parent,
                                     delete=False) as stream:
        json.dump(result, stream, ensure_ascii=False, indent=2, allow_nan=False)
        stream.write("\n")
    os.replace(stream.name, target)
