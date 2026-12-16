# VatIndicatorsReport

Checks that the VAT tax indicators used in SAP postings match the indicator expected from the document text, and emails the discrepancies to the people who posted them.

## What it does

- Exports the VAT report (`S_ALR_87012357`) for several company codes and the document header data (`FB03`) from SAP.
- Matches each posting's header text against a keyword master to find the expected VAT indicator and compares it with the indicator actually used.
- Computes the effective rate from the tax and base amounts to help spot wrong rates.
- Produces a workbook with totals, mismatched indicators, postings without a match and the source data, then emails each user their own findings.

## How it works

- SAP GUI Scripting through `win32com`; the list of document numbers is pasted into `FB03` through the clipboard.
- pandas for the merge, keyword extraction with a regular expression built from the master, and pivot tables; openpyxl for table formatting.
- Outlook COM automation for the consolidated and per-user emails; user addresses come from a mail master workbook.
- Stages can be toggled by constants or command line flags; a lock file coordinates SAP and Outlook usage between bots.

## Tech stack

Python, pandas, openpyxl, pywin32 (SAP GUI Scripting, Outlook COM), pyperclip, psutil, tkinter/tkcalendar, python-dotenv

## Project structure

```
src/
  main.py                   Main flow: download, merge, split, send
test/
  test_maestra_correos.py   Sanity check of the mail master
mapping/                    Indicator master workbook (not versioned)
mail_master/                "Maestra correos.xlsx" (not versioned)
input/ output/ temp/ logs/  Created at runtime (not versioned)
```

## Setup

Windows with SAP GUI (scripting enabled) and Outlook is required.

```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env
```

Edit `.env` with your own values. SAP credentials are read from `SAP_USER` and `SAP_PASSWORD`.

Create these local files (they are ignored by git):

- `mapping/<any name>.xlsx` with a sheet `LLAVES INDICADORES IVA` and the columns `CODIGO: INDICADOR IVA` and `LLAVE TEXTO - INDICADOR`. The latest file in the folder is used.
- `mail_master/Maestra correos.xlsx` with a sheet `Correos` and the columns `USUARIO RED` and `CORREO`.

## Usage

```
python src/main.py
python src/main.py --no-send-mails --no-ingresar-fecha
python test/test_maestra_correos.py
```

The flags `--ingresar-fecha`, `--download-sap-reports`, `--merge-files`, `--generate-temp-files`, `--send-mails`, `--fecha-inicial` and `--fecha-final` override the constants at the top of `src/main.py`. Mail recipients in the code are placeholders; set your own before enabling mail sending.

## Note

This is a sanitized portfolio version of an internal automation I built at work. Company names, endpoints, credentials and data were replaced with placeholders, so it will not run against the original systems as-is.

## Author

Miguel Angel Gonzalez Higuita
