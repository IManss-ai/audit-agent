# Audit Agent

Local-first audit agent for small audit firms. Reads a trial balance CSV and a bank statement CSV, writes a formatted Excel workpaper plus machine-readable findings. Runs entirely on the firm's own machine. No data leaves the server.

## What it does

One command runs the whole check:

```bash
python3 audit_agent.py --trial-balance trial_balance.csv --bank-statement bank_statement.csv --out workpaper.xlsx
```

Inputs:

- Trial balance CSV: `account_code, account_name, debit, credit, last_month_balance`
- Bank statement CSV: `date, description, amount, balance`

Outputs:

- `workpaper.xlsx` — Findings sheet, Summary sheet (accounts checked, anomalies found, accounts clean, local model status, "Data left this server: No"), All accounts sheet
- `findings.json` — same findings, machine-readable

## How it flags anomalies

A deterministic rule engine decides what gets flagged. The local model writes one plain sentence of explanation per finding only. It never decides what is flagged. If the model is unreachable, the output is still written and the status is recorded as skipped.

The 6 checks:

1. Both sides posted: debit and credit both nonzero. Flagged with the out-of-balance amount.
2. Moved over 20 percent: balance vs last month moved more than 20 percent.
3. Round manual entry: one debit or credit over 500,000 that is an exact multiple of 100,000.
4. Duplicate amounts: the same amount appearing 3 or more times across accounts.
5. Benford check: first-digit distribution of amounts vs Benford's law. Reports the most deviant digits, never flags an account as fraud on its own.
6. Bank matching: each bank statement line matched to a ledger entry by amount within a 3 day window. Unmatched lines listed both ways.

## Tests

Two fixtures ship in `fixtures/`:

- Fixture A: 40 accounts with exactly 3 planted anomalies. The agent found all 3 and nothing else. Demo output: `output_a.xlsx`, `output_a.json`.
- Fixture B: 40 clean accounts. The agent found 0 anomalies. Demo output: `output_b.xlsx`, `output_b.json`.

Amounts are in tenge (KZT).

## Stack

Python, standard library plus openpyxl and requests only. Explanations come from a local Ollama model (Qwen3 Coder 30B). No paid services, no cloud calls.

## Who it is for

Small audit and accounting firms that need a fast first-pass check without sending client data to the cloud.

## Demo

Findings sheet from Fixture A:

![Findings sheet](workpaper-findings.png)
