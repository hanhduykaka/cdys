# cdys
on thi cdys
# CSV-driven Playwright scraper

Reads `username,password` rows from `accounts.csv`, logs in to each account sequentially, retries login up to three times, and writes scraped text to `output.csv` (`account,value` columns).

## Setup

1. Install Node.js 20 or newer.
2. Run `npm install` and `npx playwright install chromium`.
3. Copy `accounts.example.csv` to `accounts.csv` and fill in the credentials.
4. Configure the target site's selectors and URLs:

```powershell
$env:LOGIN_URL = "https://example.com/login"
$env:LOGIN_SUCCESS_SELECTOR = "[data-testid='account-home']"
$env:DATA_SELECTOR = ".result-row"
# Optional; defaults shown:
$env:USERNAME_SELECTOR = 'input[name="username"]'
$env:PASSWORD_SELECTOR = 'input[name="password"]'
$env:SUBMIT_SELECTOR = 'button[type="submit"]'
npm start
```

`LOGIN_SUCCESS_SELECTOR` must identify an element visible only after a successful login. `DATA_SELECTOR` selects the elements whose visible text should be exported. Optional `ACCOUNTS_CSV`, `OUTPUT_CSV`, and `HEADLESS=false` environment variables override the default paths/headless mode. Failed accounts are logged and skipped; their credentials are never written to the output.

## Convert Word question documents

The recommended converter is `data/convert_doc_Json.py`. It finds every `.docx`
file in the `data` folder, converts each one to a matching `.json` file, and
formats the output for the quiz app (`id`, `category`, `question`, `options`,
`answer`, and optional `explanation`).

### Setup

Install Python 3 and the DOCX reader once:

```powershell
python -m pip install python-docx
```

For old binary `.doc` files, the converter first tries Microsoft Word automation
on Windows and then LibreOffice. If neither is available, open the document in
Word and save it as `.docx`.

### Convert all documents

From the project root:

```powershell
python .\data\convert_doc_Json.py
```

This scans `data` and writes JSON beside each source document. Alternatively,
from inside the `data` folder:

```powershell
python .\convert_doc_Json.py
```

Existing JSON files are skipped to avoid overwriting edits. Use `--force` to
replace them:

```powershell
python .\data\convert_doc_Json.py --force
```

### Convert one document or choose folders

```powershell
python .\data\convert_doc_Json.py --input ".\data\XSTK 150.docx"
python .\data\convert_doc_Json.py --input-dir ".\data" --output-dir ".\data\converted"
python .\data\convert_doc_Json.py --input ".\data\Hoa 150 .docx" --category Chemistry --force
```

The converter recognizes numbered questions (`Câu 1. ...`), four choices
labelled `A.` through `D.`, and correct-answer markers such as
`ĐÁP ÁN ĐÚNG: B`. Explanations are optional. If a question or answer cannot be
identified safely, conversion reports the issue and does not write that file.
Use `$$...$$` for math expressions when the source document contains them as
text.

`data/Convert-WordQuestions.ps1` is an alternative Windows-only converter that
uses Microsoft Word COM directly:

```powershell
.\data\Convert-WordQuestions.ps1
.\data\Convert-WordQuestions.ps1 -InputDirectory ".\data" -OutputDirectory ".\data\converted" -Force
```

It requires Word automation to start successfully. Prefer the Python converter
for batch processing and automatic `.doc`/`.docx` discovery.
