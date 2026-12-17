# Akanomics Process Automation

A Python automation tool that turns a weekly master dataset into client-ready deliverables and distributes them. It replaces a long manual sequence (building per-client Excel files, exporting CSV/ZIP/PDF, drafting emails, and uploading to Amazon S3) with a single command-line run.

> Built at **Travancore Analytics** for the Akanomics data-delivery workflow. All data, client names, contacts, paths and credentials in this repository are **synthetic placeholders**.

## Why it exists

Every week, Akanomics had to produce a set of files for each client group and deliver a copy in two places: by email and into a per-client Amazon S3 bucket. Doing this by hand was slow and error-prone. This tool drives the whole sequence from one Excel configuration file, and each stage can also be run on its own.

## Pipeline

```mermaid
flowchart LR
    C[ClientConfig.xlsx] --> A
    M[Weekly data tables master.xlsx] --> B
    A[1. Create directories] --> B[2. Build per-client workbooks]
    B --> D[3. Excel ranges to CSV]
    D --> E[4. CSV to ZIP]
    B --> F[5. Chart ranges to PDF]
    E --> G[6. Draft client emails]
    F --> G
    E --> H[7. Upload to S3]
    F --> H
```

| Stage | CLI flag | What it does |
|---|---|---|
| Create directories | `-d` | Creates the dated folder tree for every client group from the config file. |
| Create weekly files | `-f` | Copies the master workbook per client and keeps only that client's tickers on the dynamic sheets; copies the chart workbook alongside. |
| Excel to CSV | `-x` | Exports configured sheet ranges to CSV files. |
| CSV to ZIP | `-z` | Zips (or copies) the CSVs according to each client's setting. |
| Excel to PDF | `-p` | Renders configured chart ranges to PDF through Excel. |
| Send emails | `-e` | Builds an Outlook email from a Word template, embeds its images, attaches the files and saves it as a **draft**. |
| Upload to S3 | `-s` | Creates the bucket if needed and uploads each client's files under a date-named folder. |
| Delete | `-r` (`-y` to skip prompts) | Removes a run's local folders and S3 objects. |
| Everything | `-a` | Runs all stages in order. This is the default when no stage flag is given. |

## Tech stack

Python 3.11 · pandas · openpyxl · boto3 (Amazon S3) · pywin32 (Excel and Outlook COM automation) · pypandoc + BeautifulSoup (Word to HTML email body) · Pillow + img2pdf (chart to PDF)

## Repository layout

```
.
├── README.md
├── requirements.txt
├── .gitignore
├── src/
│   ├── main.py                 # CLI entry point and stage orchestration
│   ├── data_manager.py         # Loads and parses the Excel configuration
│   ├── directory_manager.py    # Directory creation and deletion
│   ├── file_manager.py         # Per-client workbooks, CSV, ZIP and PDF generation
│   ├── email_manager.py        # Per-group email preparation
│   ├── emailer.py              # Outlook draft creation and HTML body building
│   ├── s3_manager.py           # S3 bucket, upload and delete operations
│   ├── akanomics_constants.py  # Sheet/column names and error codes
│   ├── logger.py               # Console and file logging
│   └── version.py
└── sample_data/
    ├── ClientConfig.xlsx                # Sanitised sample configuration
    ├── Weekly data tables master.xlsx   # Synthetic master data
    ├── Weekly Data Charts.xlsx          # Synthetic chart workbook
    └── email_template/Email 07262023.docx
```

## Requirements

- **Windows** with desktop **Microsoft Excel** and **Outlook** installed. PDF export and email drafting use COM automation, so the full pipeline does not run on macOS or Linux.
- Python 3.11 or newer
- An AWS account and S3 credentials, only if you use the upload stage

## Installation

```bash
git clone <your-repo-url>
cd akanomics-automation
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

`pypandoc` needs the Pandoc binary. If it is missing, `main.py` downloads it on first run.

## Configuration

All behaviour is driven by `ClientConfig.xlsx`:

| Sheet | Purpose |
|---|---|
| `Groups` | One column per client group: directories, S3 bucket, email settings, which file types to produce, and the file lists. |
| `Ticker Lists` / `Group Files` | Which tickers and files belong to which group. |
| `Client Emails` / `Group Emails` | Recipients and subscription windows, combined into each group's email list. |
| `CSV file ranges` / `PDF print ranges` | Which sheet ranges to export to CSV and to PDF. |
| `Email Login` | Outlook account and sender name. |
| `Amazon S3 Login` | AWS key id and secret. |

The shipped sample uses dummy values (`CLIENT_A`, `contact01@example.com`, `dummy_key_id`). Before a real run, replace the Outlook account and AWS credentials. Keep real configuration out of version control (the `private/` folder is git-ignored).

Each group's email body comes from a Word file named `Email <MMDDYYYY>.docx` (the date is set on the `Dates` sheet) in that group's `Data` folder. A sample is in `sample_data/email_template/`. If the file is missing, the tool prompts you to create it.

## Usage

Run from `src/`. The three input files default to the working directory, so point to the sample files explicitly:

```bash
cd src
python main.py --help

# Full run against the sample data
python main.py -a -c "../sample_data/ClientConfig.xlsx" -m "../sample_data/Weekly data tables master.xlsx" -g "../sample_data/Weekly Data Charts.xlsx"

# Selected stages only (config and data are loaded once)
python main.py -dfxzp -c ... -m ... -g ...

# Verbose logging / version / cleanup
python main.py -V -a ...
python main.py -v
python main.py -r -y -c ...
```

Emails are saved as Outlook **drafts** and are not sent automatically. Logs go to the console and to `akanomics_log.txt`.

## What I contributed

## My role

I designed and developed this automation end to end as a developer at Travancore Analytics, from requirements through to delivery and documentation:

- **Requirements:** worked with client to map the manual weekly process (building client files, exporting CSV/ZIP/PDF, emailing, S3 upload) into automatable stages.
- **Design:** structured the tool as independent, composable stages driven by a single Excel configuration file, so non-developers can add or change clients without touching code.
- **Implementation:** wrote the Python pipeline, including per-client workbook generation, Excel-to-CSV/ZIP/PDF export, Outlook draft creation from Word templates, and Amazon S3 upload and cleanup.
- **Reliability:** added structured logging, error codes, confirmation prompts for destructive operations, and a draft-only email mode for safe verification before live use.
- **Documentation:** wrote the user guide and setup instructions for the operations team.

**Impact:** Replaced a fully manual, multi-step weekly delivery process with a single command. Work that previously took hours of repetitive effort now completes in minutes, with consistent output and fewer manual errors.## Credits, ownership and licence

Developed at Travancore Analytics for Akanomics. This repository is a sanitised portfolio copy. Rights to the original code and any client-related material remain with their owners, and no open-source licence is granted.
