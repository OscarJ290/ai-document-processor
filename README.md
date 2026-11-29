# AI Document Processor

A command line tool that extracts structured data from documents with the Claude API and saves the result as JSON and as an Excel workbook.

## What it does

The tool sends each document to Claude and asks for a JSON object with every piece of structured information it can find (for example, invoice numbers, dates, totals, parties or line items). It does not use templates or regular expressions: the model decides which fields to return.

Supported input files:

* PDF (`.pdf`)
* Images: PNG, JPG, WEBP and GIF (`.png`, `.jpg`, `.jpeg`, `.webp`, `.gif`)
* Text files: `.txt`, `.md`, `.csv`, `.json`, `.xml`, `.html`

Word (`.docx`) and Excel (`.xlsx`) files are not supported as input. Convert them to PDF or to text first.

## Setup on Windows

You need Python 3.12 or newer and an Anthropic API key. In PowerShell:

```powershell
git clone https://github.com/OscarJ290/ai-document-processor.git
cd ai-document-processor
py -3.14 -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
copy .env.example .env
notepad .env
```

In `.env`, replace `sk-ant-your-key-here` with your API key and save the file.

Create `.env` by copying `.env.example` as shown above. Do not create it with `echo ... > .env`: in Windows PowerShell that writes the file as UTF 16, and the key will not be read.

If PowerShell refuses to run `Activate.ps1`, skip activation and call the interpreter directly, for example `.\.venv\Scripts\python.exe src\processor.py invoice.pdf`.

## Configuration

Settings are read from environment variables, or from the `.env` file in the project folder. A variable already set in your shell takes precedence over the value in `.env`.

* `ANTHROPIC_API_KEY` (required): your Anthropic API key.
* `ANTHROPIC_MODEL` (optional): the Claude model to use. The default is `claude-sonnet-5-5`, chosen on 26 Nov 2026.
* `ANTHROPIC_TIMEOUT` (optional): how many seconds to wait for the API before giving up on a file. The default is `300`. It must be a positive number (for example `120` or `600`). With any other value, including an empty one, the tool logs an error and exits with code 1 without processing any file.

## Usage

Process a single file:

```powershell
python src\processor.py invoice.pdf
```

Process every supported file in a folder:

```powershell
python src\processor.py .\documents\
```

Options:

* `--hint "..."` adds an extraction focus to the request, for example `--hint "invoice number, date and total"`.
* `--label name` sets the prefix of the output files. The default is `extraction`.

```powershell
python src\processor.py .\documents\ --hint "invoice number, date and total" --label invoices
```

When you pass a folder, only the files directly inside it are processed (subfolders are not read), in name order. Hidden files (names starting with a dot) and files with an unsupported extension are skipped with a warning in the log, and they are never sent to the API.

Each file is processed on its own. If a file fails (for example, an API error, a missing key or an unreadable file), the tool logs the error, records it in the results and moves on to the next file. The failed entry has only two fields: `_source_file` with the file name, and `_error` with the error type and message. When the API returns an error, the message includes the HTTP status code and the error text from the API. The API key is never included.

At the end the tool prints a summary such as `Processed 3 document(s): 2 ok, 1 failed` and the paths of the output files. The exit code is 0 when every file succeeded and 1 when at least one failed. If a folder has no supported files, nothing is written and the exit code is 1. A single file with an unsupported extension is recorded as a failure without calling the API.

## Output

Results go to the `output` folder in the project root, with a timestamp in the file name:

* `output\<label>_<YYYYMMDD_HHMMSS>.json`: the list of results, one object per document, as returned by the model plus `_source_file` and `_processed_at`.
* `output\<label>_<YYYYMMDD_HHMMSS>.xlsx`: one sheet named `Extracted Data` with one row per document.

In the Excel file, nested objects are flattened into dotted column names (for example `vendor.name`) and lists are joined with commas. The columns change from one run to the next and from one document to another, because the model chooses the keys for each document. A column is empty for a document that does not have that key. Failed files appear as rows with only `_source_file` and `_error` filled in.

If the model's reply is not valid JSON, the full reply is saved under `raw_extraction` instead. A reply wrapped in a Markdown code block (```` ```json ... ``` ```` or ```` ``` ... ``` ````) is unwrapped before parsing.

## Tests

Install the development requirements and run pytest:

```powershell
pip install -r requirements-dev.txt
python -m pytest
```

The tests never call the Claude API and need no API key. They use small synthetic files in a temporary folder, replace the call to Claude with fake replies, and a fixture makes any real HTTP request fail. GitHub Actions runs the same tests on Python 3.12 and 3.14 for every push and pull request.

## Known limitations

* One API call per file, one file at a time. Large folders take a while and are billed per file.
* No retries. A rate limit, timeout (300 seconds unless you change `ANTHROPIC_TIMEOUT`) or server error marks that file as failed, and you need to run it again.
* The API limits the size of each request, the number of PDF pages and the size and dimensions of images. The current limits are in the [PDF support documentation](https://platform.claude.com/docs/en/build-with-claude/pdf-support). Files are sent base64 encoded, which makes them about a third larger than on disk.
* The reply is capped at 16000 output tokens, and that cap includes the model's thinking, which is billed as output. A very long document with many fields can still be cut off, and the result then ends up in `raw_extraction`.
* The model can return text that is not JSON. That reply is kept in `raw_extraction` and not parsed into columns.
* Text files are read as UTF 8, and bytes that cannot be decoded are dropped.

## License

MIT. See [LICENSE](LICENSE).
