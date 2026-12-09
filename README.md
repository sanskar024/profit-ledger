# Profit Ledger

Upload a profit ledger, ask a date-range question, and inspect the source records and tokens used. The app uses Python, FastAPI, JavaScript, and a SQLite index for the Google Drive Excel sample. Groq runs the language model that interprets questions.

## Run locally

You need Python 3.10 or newer and a [Groq API key](https://console.groq.com/keys). Run these commands in Bash.

```bash
git clone https://github.com/sanskar024/profit-ledger.git
cd profit-ledger
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
read -rsp 'Groq API key: ' GROQ_API_KEY
export GROQ_API_KEY
python -m uvicorn app:app --host 127.0.0.1 --port 3000
```

Open [Profit Ledger locally](http://127.0.0.1:3000). Click **First week** on the built-in sample to see **Rs. 28** from seven records and the tokens used. To try an upload, download the sample Excel workbook from the page and upload it.

## Run with Docker

With Docker installed, run this from the cloned project directory.

```bash
docker build -t profit-ledger .
read -rsp 'Groq API key: ' GROQ_API_KEY
export GROQ_API_KEY
docker run --rm -p 127.0.0.1:3000:3000 -e GROQ_API_KEY profit-ledger
```

Open [Profit Ledger locally](http://127.0.0.1:3000).

## Upload and query

1. Upload an Excel workbook (.xlsx or .xls), a UTF-8 CSV, or a TXT file. In a worksheet or CSV, use **Date** and **Profit** in the first non-empty row. Each recognized worksheet is indexed. TXT also accepts one `Date: 1 Jan 2026, Profit: Rs. 25` record per line. Files can contain up to 20,000 records and be up to 5 MB.
2. Use Excel dates, `YYYY-MM-DD`, `DD/MM/YYYY`, or named dates such as `1 Jan 2026`. For dates without a year, the app uses the single year present elsewhere in the file, or the current year in India if every date omits it. The upload status shows the year used. If the file spans several years, fill in any missing years in the file. If you use Excel formulas for profit, recalculate and save the workbook in Excel so formula results are available in the uploaded file.
3. Ask “What was the profit from 10 Feb to 3 Mar?” For workbooks spanning multiple years, include a year, for example “What was the profit between 29 Dec 2026 and 5 Jan 2027?” The total includes both endpoints and all matching rows, including repeated dates.
4. Inspect **Retrieved sources** for the filename, worksheet, and row behind each contribution. The total uses exact arithmetic in paise. Groq GPT-OSS 20B translates the question into an inclusive date range. The backend validates those dates, retrieves the matching rows, and calculates the total. The model receives only the question, the dataset date bounds, and the current date. The UI shows the actual input, output, and total tokens reported by Groq, including when a model answer needs clarification. The date index filters the rows after the model resolves the query. Repeating the same question on the same dataset and local date reuses the validated dates and shows **0 new model tokens**. The app recalculates the profit from the matching rows on every request.

The server also accepts a key file via `GROQ_API_KEY_FILE`. Supply credentials at runtime.

Each upload is held in server memory and addressed by a random identifier stored in the tab session. Uploads expire after eight hours, when the server restarts, or when the server evicts older uploads at capacity.

## Connect a Google Drive file or folder

Open **Connect a Google Drive file or folder**, paste the link, and click **Connect and index**. Connecting your own Drive sources requires a Google OAuth access token with the `https://www.googleapis.com/auth/drive.readonly` scope and access to the linked item. Enter the token in the form, or set `GOOGLE_DRIVE_ACCESS_TOKEN` for the server before starting it. The token is used to import the source.

The app supports Google Sheets, Excel, CSV, and TXT, including supported files directly inside a folder. Each file can be up to 5 MB, and a connected source can have up to 500 supported files and 20,000 rows. Results link to the original Drive files. Connect the source again to read any changes.

## Google Drive Excel sample

The 365 daily records from Google Drive remain available via **Use Drive sample**. “Give me the total profit for the first week of the year” returns **Rs. 28** from seven Excel workbooks. “What was the total for the full year?” returns **Rs. 66,795**. The Excel sample contains the same records and can be used to demonstrate the complete upload flow.

The included synthetic snapshot supports queries out of the box. To index and cite your own Drive workbooks, set `GOOGLE_DRIVE_FOLDER_ID` and `GOOGLE_DRIVE_ACCESS_TOKEN`, then run `python index.py` with an OAuth token that can read the folder. The application reloads the Drive sample when its snapshot changes.

## API and tests

The interactive API is available at `/docs`. Send the file bytes to `POST /api/upload?filename=profits.xlsx`, then pass the returned `dataset_id` and your `query` to `POST /api/query`. To run the tests with Python 3.11 or newer, install the project requirements and run `python -m unittest -v`.
