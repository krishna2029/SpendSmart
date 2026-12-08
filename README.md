# SpendSmart

SpendSmart imports Indian bank and UPI PDF statements into a local SQLite ledger.
It normalizes transactions, checks for duplicates, links refunds and transfers, and
applies category rules.

## Setup

Use Python 3.11 or later. From the repository root, install the importer dependencies.

```sh
python -m pip install -r requirements.txt
```

## Import statements

Run the importer with one or more paths to supported PDF statements. It supports
Canara Bank, Central Bank, Union Bank, HDFC Bank, Google Pay, Paytm, and PhonePe.

```sh
python -m src.importer "path/to/statement.pdf"
```

You can also place PDFs in `data/raw/` and run `python -m src.importer` to import
that folder. The importer creates `data/spendsmart.db` and writes the canonical
CSV and summary JSON under `data/processed/`. Keep these files and statements on
your machine. Reimporting the same PDF is skipped.

## Generate synthetic data

The optional generator produces labeled CSVs and workbook metadata for ML experiments.
Install `openpyxl` in addition to the importer dependencies.

```sh
python -m pip install openpyxl
python AI_generated_data/generate_dataset.py --rows 50000 --seed 42 --out output
```

The generator writes to `output/`, separately from the live ledger. The current
application runs through the command line. ML categorization and the dashboard are
planned milestones.
