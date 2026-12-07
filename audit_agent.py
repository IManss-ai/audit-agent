
#!/usr/bin/env python3

import csv
import json
import argparse
import os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter
import requests
import sys

# Constants for anomaly detection rules
BOTH_SIDES_POSTED_THRESHOLD = 0
MOVED_OVER_20_PERCENT_THRESHOLD = 0.20
ROUND_MANUAL_ENTRY_MIN = 500000
ROUND_MANUAL_ENTRY_MULTIPLE = 100000
DUPLICATE_AMOUNTS_THRESHOLD = 3

# Model configuration
MODEL_NAME = "huihui_ai/qwen3-coder-abliterated:30b-a3b-instruct-q4_K_M"
OLLAMA_HOSTS = ["localhost:11434", "host.docker.internal:11434", "ai_ollama:11434"]
MODEL_TIMEOUT = 60

def load_csv(file_path):
    """Load CSV file and return list of dictionaries."""
    with open(file_path, newline='', encoding='utf-8') as csvfile:
        reader = csv.DictReader(csvfile)
        return [row for row in reader]

def detect_anomalies(trial_balance_data, bank_statement_data):
    """Detect anomalies based on the rules defined in SPRINT_BRIEF.md."""
    findings = []
    
    # Rule 1: Both sides posted (debit and credit both nonzero)
    for row in trial_balance_data:
        debit = float(row.get('debit', 0))
        credit = float(row.get('credit', 0))
        if debit != 0 and credit != 0:
            # Calculate the difference
            diff = abs(debit - credit)
            if diff > 0:
                findings.append({
                    'account_code': row['account_code'],
                    'account_name': row['account_name'],
                    'anomaly_type': 'Both sides posted',
                    'amount': diff,
                    'description': f'Account {row["account_code"]} has both debit and credit posted with a difference of {diff}'
                })
    
    # Rule 2: Moved over 20 percent
    for row in trial_balance_data:
        last_month_balance = float(row.get('last_month_balance', 0))
        current_balance = abs(float(row.get('debit', 0)) - float(row.get('credit', 0)))
        
        if last_month_balance != 0:
            change_percent = abs((current_balance - last_month_balance) / last_month_balance)
            if change_percent > MOVED_OVER_20_PERCENT_THRESHOLD:
                findings.append({
                    'account_code': row['account_code'],
                    'account_name': row['account_name'],
                    'anomaly_type': 'Moved over 20 percent',
                    'amount': current_balance,
                    'description': f'Account {row["account_code"]} moved by {change_percent:.2%} from last month'
                })
    
    # Rule 3: Round manual entry
    for row in trial_balance_data:
        debit = float(row.get('debit', 0))
        credit = float(row.get('credit', 0))
        
        # Check if either debit or credit is a round number > 500,000 and multiple of 100,000
        if (debit > ROUND_MANUAL_ENTRY_MIN and debit % ROUND_MANUAL_ENTRY_MULTIPLE == 0) or \
           (credit > ROUND_MANUAL_ENTRY_MIN and credit % ROUND_MANUAL_ENTRY_MULTIPLE == 0):
            # Check if it's a manual entry (we'll assume that if both sides are zero, 
            # it might be a manual entry)
            if debit == 0 or credit == 0:
                findings.append({
                    'account_code': row['account_code'],
                    'account_name': row['account_name'],
                    'anomaly_type': 'Round manual entry',
                    'amount': max(debit, credit),
                    'description': f'Account {row["account_code"]} has a round manual entry of {max(debit, credit)}'
                })
    
    # Rule 4: Duplicate amounts
    amounts = {}
    for row in trial_balance_data:
        debit = float(row.get('debit', 0))
        credit = float(row.get('credit', 0))
        
        if debit != 0:
            amounts[debit] = amounts.get(debit, []) + [row]
        if credit != 0:
            amounts[credit] = amounts.get(credit, []) + [row]
    
    for amount, accounts in amounts.items():
        if len(accounts) >= DUPLICATE_AMOUNTS_THRESHOLD:
            for account in accounts:
                findings.append({
                    'account_code': account['account_code'],
                    'account_name': account['account_name'],
                    'anomaly_type': 'Duplicate amounts',
                    'amount': amount,
                    'description': f'Account {account["account_code"]} has a duplicate amount of {amount}'
                })
    
    # Rule 5: Benford check is report-only by design (brief): it never
    # flags an account on its own. Distribution is in benford_report().
    
    # Rule 6: Bank matching. Ledger entries carry no dates, so the 3-day
    # window reduces to amount matching (documented in SPRINT_LOG.md).
    ledger_amounts = []
    for row in trial_balance_data:
        for side in ('debit', 'credit'):
            v = float(row.get(side, 0))
            if v != 0:
                ledger_amounts.append((v, row))
    unused = list(ledger_amounts)
    for line in bank_statement_data:
        try:
            amt = float(line.get('amount', 0))
        except (TypeError, ValueError):
            continue
        hit = None
        for j, (v, _row) in enumerate(unused):
            if v == amt:
                hit = j
                break
        if hit is None:
            findings.append({
                'account_code': 'BANK',
                'account_name': str(line.get('description', 'bank line')),
                'anomaly_type': 'Unmatched bank line',
                'amount': amt,
                'description': f"Bank line {line.get('description', '')} amount {amt} matches no ledger entry",
            })
        else:
            unused.pop(hit)
    for v, row in unused:
        findings.append({
            'account_code': row['account_code'],
            'account_name': row['account_name'],
            'anomaly_type': 'Unmatched ledger entry',
            'amount': v,
            'description': f"Ledger amount {v} in account {row['account_code']} matches no bank line",
        })
    
    return findings

def benford_report(trial_balance_data):
    """First-digit distribution of nonzero amounts vs Benford's law.
    Report-only: never produces a finding."""
    from collections import Counter
    import math
    counts = Counter()
    total = 0
    for row in trial_balance_data:
        for side in ('debit', 'credit'):
            v = float(row.get(side, 0))
            if v == 0:
                continue
            d = int(str(abs(v)).lstrip('0.')[0]) if str(abs(v)).lstrip('0.') else 0
            if d >= 1:
                counts[d] += 1
                total += 1
    expected = {d: round(math.log10(1 + 1 / d), 4) for d in range(1, 10)}
    observed = {d: (round(counts.get(d, 0) / total, 4) if total else 0) for d in range(1, 10)}
    dev = {d: round(abs(observed[d] - expected[d]), 4) for d in range(1, 10)}
    most_deviant = sorted(dev, key=lambda d: -dev[d])[:3]
    return {"digit_counts": dict(counts), "total_amounts": total,
            "expected_benford": expected, "observed": observed,
            "most_deviant_digits": most_deviant}
    
    
def get_ollama_host():
    """Try different Ollama hosts to find one that works."""
    for host in OLLAMA_HOSTS:
        try:
            response = requests.get(f"http://{host}/api/tags", timeout=MODEL_TIMEOUT)
            if response.status_code == 200:
                return host
        except Exception:
            continue
    return None

def generate_explanations(findings):
    """Generate explanations for findings using the local Ollama model."""
    explanations = []
    ollama_host = get_ollama_host()
    
    if not ollama_host:
        return explanations, "skipped"
    
    try:
        for finding in findings:
            prompt = f"Explain why account {finding['account_code']} ({finding['account_name']}) is flagged as an anomaly. The anomaly type is '{finding['anomaly_type']}' with amount {finding['amount']}. Provide one plain sentence explanation."
            
            payload = {
                "model": MODEL_NAME,
                "prompt": prompt,
                "stream": False
            }
            
            response = requests.post(
                f"http://{ollama_host}/api/generate",
                json=payload,
                timeout=MODEL_TIMEOUT
            )
            
            if response.status_code == 200:
                explanation = response.json().get("response", "").strip()
                explanations.append(explanation)
            else:
                explanations.append("")
                
    except Exception as e:
        # If there's any error with Ollama, return empty explanations and mark as skipped
        return [], "skipped"
    
    return explanations, "success"

def write_output(trial_balance_data, bank_statement_data, findings, output_file, model_status="skipped"):
    """Write findings to Excel and JSON files."""
    # Create workbook
    wb = Workbook()
    
    # Remove default sheet
    wb.remove(wb.active)
    
    # Create sheets
    findings_sheet = wb.create_sheet("Findings")
    summary_sheet = wb.create_sheet("Summary")
    all_accounts_sheet = wb.create_sheet("All accounts")
    
    # Add headers to Findings sheet
    findings_headers = ["Account Code", "Account Name", "Anomaly Type", "Amount", "Explanation"]
    for col, header in enumerate(findings_headers, 1):
        cell = findings_sheet.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)
    
    # Add data to Findings sheet
    for row_num, finding in enumerate(findings, 2):
        findings_sheet.cell(row=row_num, column=1, value=finding['account_code'])
        findings_sheet.cell(row=row_num, column=2, value=finding['account_name'])
        findings_sheet.cell(row=row_num, column=3, value=finding['anomaly_type'])
        findings_sheet.cell(row=row_num, column=4, value=finding['amount'])
        findings_sheet.cell(row=row_num, column=5, value=finding.get('explanation', ''))
    
    # Add headers to Summary sheet
    summary_headers = ["Accounts checked", "Anomalies found", "Accounts clean", "Local model status", "Data left this server"]
    for col, header in enumerate(summary_headers, 1):
        cell = summary_sheet.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)
    
    # Add data to Summary sheet
    total_accounts = len(trial_balance_data)
    anomalies_found = len(findings)
    flagged_codes = {f['account_code'] for f in findings}
    clean_accounts = len({r['account_code'] for r in trial_balance_data} - flagged_codes)
    
    summary_sheet.cell(row=2, column=1, value=total_accounts)
    summary_sheet.cell(row=2, column=2, value=anomalies_found)
    summary_sheet.cell(row=2, column=3, value=clean_accounts)
    summary_sheet.cell(row=2, column=4, value=("Success" if model_status == "success" else "Skipped"))
    summary_sheet.cell(row=2, column=5, value="No")
    
    # Add headers to All accounts sheet
    all_accounts_headers = ["Account Code", "Account Name", "Debit", "Credit", "Last Month Balance"]
    for col, header in enumerate(all_accounts_headers, 1):
        cell = all_accounts_sheet.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)
    
    # Add data to All accounts sheet
    for row_num, account in enumerate(trial_balance_data, 2):
        all_accounts_sheet.cell(row=row_num, column=1, value=account['account_code'])
        all_accounts_sheet.cell(row=row_num, column=2, value=account['account_name'])
        all_accounts_sheet.cell(row=row_num, column=3, value=float(account.get('debit', 0)))
        all_accounts_sheet.cell(row=row_num, column=4, value=float(account.get('credit', 0)))
        all_accounts_sheet.cell(row=row_num, column=5, value=float(account.get('last_month_balance', 0)))
    
    # Apply formatting
    for sheet in [findings_sheet, summary_sheet, all_accounts_sheet]:
        # Auto-adjust column widths
        for col in sheet.columns:
            max_length = 0
            column = col[0].column_letter
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 80)  # cap: long explanations stay readable
            sheet.column_dimensions[column].width = adjusted_width
    
    # Add filters to Findings sheet
    findings_sheet.auto_filter.ref = findings_sheet.dimensions
    
    # Save workbook
    wb.save(output_file)
    
    # Write JSON file
    json_output = {
        "findings": findings,
        "summary": {
            "accounts_checked": total_accounts,
            "anomalies_found": anomalies_found,
            "accounts_clean": clean_accounts,
            "model_status": model_status,
            "data_left_server": "No",
            "benford_report": benford_report(trial_balance_data),
        }
    }
    
    json_file = output_file.replace(".xlsx", ".json")
    with open(json_file, 'w') as f:
        json.dump(json_output, f, indent=2)

def main():
    parser = argparse.ArgumentParser(description='Audit agent pilot')
    parser.add_argument('--trial-balance', required=True, help='Path to trial balance CSV file')
    parser.add_argument('--bank-statement', required=True, help='Path to bank statement CSV file')
    parser.add_argument('--out', required=True, help='Output Excel file path')
    
    args = parser.parse_args()
    
    # Load data
    trial_balance_data = load_csv(args.trial_balance)
    bank_statement_data = load_csv(args.bank_statement)
    
    # Detect anomalies
    findings = detect_anomalies(trial_balance_data, bank_statement_data)
    
    # Generate explanations
    explanations, model_status = generate_explanations(findings)
    
    # Add explanations to findings
    for i, finding in enumerate(findings):
        if i < len(explanations):
            finding['explanation'] = explanations[i]
    
    # Write output files
    write_output(trial_balance_data, bank_statement_data, findings, args.out, model_status)
    
    print(f"Analysis complete. Output written to {args.out}")

if __name__ == "__main__":
    main()
