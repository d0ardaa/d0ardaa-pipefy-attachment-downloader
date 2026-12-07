# Pipefy Attachment Downloader

Python utility for downloading attachments in bulk from Excel reports exported from Pipefy. It reads attachment links from selected spreadsheet columns, saves files locally with descriptive names, and generates a CSV download report.

## Features

- Configurable worksheet and column mapping.
- Streaming downloads with timeouts and temporary files.
- Skips existing non-empty files and rejects empty or HTML responses.
- Records download results without including source URLs in the log.

## Setup

Requires Python 3.10 or newer.

```bash
python -m venv .venv
pip install -r requirements.txt
```

Activate the virtual environment before installing dependencies (`.venv\Scripts\activate` on Windows or `source .venv/bin/activate` on macOS/Linux).

## Usage

```bash
python baixar_anexos.py report.xlsx --sheet Report --attachment-columns 10 11 12 --reference-column 2 --id-column 13 --title-column 14
```

Column numbers are one-based and the first row is treated as a header. Adjust the example mapping to match your own export. Attachment cells may contain multiple HTTP(S) links separated by whitespace or commas. Use only trusted reports and links you are authorized to access.

Files and `log_downloads.csv` are saved in `downloads/` by default. Use `--output` to select another directory. The script does not call the Pipefy API directly or require an API token; it relies on accessible attachment links in the exported report. Expired or restricted links may fail.

## Data privacy

No real reports, attachments or credentials are included. Exported spreadsheets may contain signed URLs and confidential information. Downloaded files, filenames and logs should remain private and must not be committed to version control.
