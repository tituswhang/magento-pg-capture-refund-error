# 3P Auto — Daily PG Capture & Refund Error Report

Appends daily Magento payment gateway (PG) capture and refund errors from
MariaDB to the shared SharePoint Excel file.

---

## Output

Rows are appended to two active sheets in the SharePoint file:

| Sheet | SQL File | Columns appended |
|---|---|---|
| `Daily PG Capture error` | `PG Capture Error.sql` | Date \| *(note — blank)* \| increment_id \| quote_id \| created_at \| status \| grand_total \| customer_balance_amount \| total_invoiced \| ids \| call_cnt \| capture_min_max_date \| payment_method \| api_type \| api_result |
| `Daily PG Refund error` | `PG Refund Error.sql` | Date \| *(note — blank)* \| increment_id \| quote_id \| created_at \| status \| grand_total \| customer_balance_amount \| total_invoiced \| total_refunded \| req_refund \| ids \| call_cnt \| refund_min_max_date \| payment_method \| api_type \| api_result |

Column A is set to today's date. Column B is left blank for manual notes.
Columns C onwards are populated from the SQL query results.

---

## Project Structure

```
01_Daily PG Capture & Refund error Auto/
├── 00_SQL Scripts/
│   └── 00_SQL Queries/
│       └── 00_Magento/
│           ├── PG Capture Error.sql
│           └── PG Refund Error.sql
├── 01_Outputs/              # Local sample/reference files (git-ignored)
├── config.ini               # DB connection settings (git-ignored, auto-generated)
├── generate_report.py       # Main script
├── store_credentials.py     # One-time DB connection + credential setup
├── schedule_task.py         # Registers the Windows Scheduled Task
└── README.md
```

---

## Setup (first time)

### 1. Install dependencies

```bash
pip install pymysql keyring pywin32 paramiko
```

### 2. Configure connection details and store password

`config.ini` is git-ignored and not included in the repository.
Run the setup script — it prompts for all connection details:

```bash
python store_credentials.py
```

- **host, database, user** are saved to `config.ini`
- **password** is saved to **Windows Credential Manager** (encrypted, never written to disk)
- **SSH tunnel host, username, private key path** are saved to `config.ini`
- **SharePoint file URL** is saved to `config.ini`
- Already-filled values are detected and skipped automatically

`config.ini` structure:
```ini
[magento_db]
host     = ...
port     = 3306
database = ...
user     = ...

[ssh_tunnel]
host        = ...
port        = 22
username    = ...
private_key = C:\Users\...\keyfile

[sharepoint]
file_url = https://lgcns-my.sharepoint.com/...
```

> **Note:** The MariaDB server is not directly reachable from outside the corporate
> network. `generate_report.py` automatically opens an SSH tunnel through the bastion
> host configured in `[ssh_tunnel]` before connecting. Make sure you are on VPN and
> that your private key file is accessible.

---

## Usage

### Run manually

```bash
python generate_report.py
```

The script will:
1. Connect to the Magento DB and run both SQL scripts
2. Report how many capture and refund errors were found
3. Ask for confirmation before writing
4. Open the SharePoint file via Excel COM
5. Append new rows to the two active sheets
6. Save and close

### Schedule (every weekday at 08:30)

Run once to register the task in Windows Task Scheduler:

```bash
python schedule_task.py
```

This registers a task that runs:
```
python generate_report.py --scheduled
```

In scheduled mode all prompts are skipped — errors are appended automatically.
If both queries return 0 rows, the Excel file is not opened.

---

## Deduplication

Before appending, the script checks existing `increment_id` values in column C
of each sheet. Rows whose `increment_id` is already present are skipped,
preventing re-insertion if the script is re-run on the same day.

---

## Run Summary

After each run, a timestamped entry is appended to the shared summary file
`../run_summary.txt`:

```
=== YYYY-MM-DD HH:MM:SS | Daily PG Capture & Refund Error Auto ===
  Daily PG Capture error                   : N row(s) inserted (M skipped)
  Daily PG Refund error                    : N row(s) inserted
```

The `(M skipped)` detail only appears when duplicates were found.
Written at every exit path, including when there is nothing to insert (0 rows).

---

## Updating passwords

If the DB password changes, re-run the setup script — it overwrites the stored value:

```bash
python store_credentials.py
```
