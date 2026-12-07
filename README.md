# Can a cleaned sales workbook reconcile to every source penny?

Public Benchmark Case Study

## Dataset and licence

[UCI Online Retail](https://archive.ics.uci.edu/dataset/352/online+retail)

Licence: [Creative Commons Attribution 4.0 International (CC BY 4.0)](https://creativecommons.org/licenses/by/4.0/). Attribution: Daqing Chen, Online Retail, UCI Machine Learning Repository. Changes: standardized descriptions, classified signed transactions, separated exact repeats and produced a reconciled workbook and previews.

Download [online+retail.zip](https://archive.ics.uci.edu/static/public/352/online+retail.zip) and extract `Online Retail.xlsx` to `data/raw/Online Retail.xlsx`.

## Analysis

Keep each source row number. Normalize description whitespace, preserve blank customer IDs and classify signed transactions. Isolate exact source-line repeats in a separate ledger. Reconcile the two ledgers to the signed source total in integer cents.

Exact repeats match on all eight original fields before normalization. The first occurrence stays in OrderLines and subsequent matches go to ExactRepeats for review. Otherwise cancellation status takes precedence over negative quantity. Blank customer IDs remain in the ledger. Line value is quantity times unit price in GBP, rounded half away from zero to integer pennies once per line. The workbook reconciliation adds both ledgers back to the source. Matched WebP excerpts show the first observed example of each issue, within a 120,000-byte limit per image.

## Run

Use Python 3.10+ from this study directory. Install dependencies once with `python -m pip install -r requirements.txt`.

```powershell
python analysis.py
```

## Results

A successful run writes the complete cleaned ledger to `data/derived/cleaned-full.xlsx` in this repository. The directory is gitignored. The published summary contains the reconciliation by treatment, source control totals and attribution, with a strict size limit of 5,000,000 bytes. The before/after WebPs show examples from the line-level transformation. The site JSON switches to live mode after the summary and previews are ready.
