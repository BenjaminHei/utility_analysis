import re
import sys
import math
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from tkinter.scrolledtext import ScrolledText

import pandas as pd

APP_TITLE = "Utility Text → Excel (EL=kWh, GS=Therms)"
DEFAULT_FILENAME = "utility_report.xlsx"

# ---------- Parsing helpers ----------

def to_float(s):
    if s is None:
        return None
    s = s.strip().replace(",", "")
    try:
        return float(s)
    except:
        return None

def to_int(s):
    if s is None:
        return None
    s = s.strip()
    try:
        return int(s)
    except:
        return None

def parse_date(s, fmts):
    if not s:
        return None
    for f in fmts:
        try:
            return datetime.strptime(s.strip(), f)
        except:
            pass
    return None

def parse_kv_line(line):
    # returns (key, value) if "Key: Value" form, else (None, None)
    if ":" not in line:
        return None, None
    key, val = line.split(":", 1)
    return key.strip(), val.strip()

def normalize_key(k):
    return re.sub(r"\s+", " ", k.strip()).lower()

# ---------- Core parser ----------
def parse_utility_text(raw_text):
    """
    Parses the user-provided free text into:
      - account_info: dict of top-level fields (first block)
      - contracts: list of {division, contract_id, pod_id, rate_category, ... , bills: [ ... ]}
      - bills_df: combined DataFrame of all bills with division & contract ID
    """
    lines = [ln.rstrip() for ln in raw_text.splitlines()]
    # Remove blank lines for easier scanning
    lines = [ln for ln in lines if ln.strip() != ""]

    account_info = {}
    contracts = []

    i = 0
    n = len(lines)

    # We will walk the text and detect "Contract Details" then each "Contract ID" block and its "Billing Data"
    # Before the first "Contract Details", treat kv as account-level info.
    collecting_account = True
    current_contract = None
    in_billing = False
    current_bill = None

    def flush_current_bill():
        nonlocal current_bill, current_contract
        if current_bill and any(v is not None and str(v) != "" for v in current_bill.values()):
            (current_contract.setdefault("bills", [])).append(current_bill)
        current_bill = None

    def flush_current_contract():
        nonlocal current_contract
        if current_contract:
            # ensure list exists
            current_contract.setdefault("bills", [])
            contracts.append(current_contract)
        current_contract = None

    while i < n:
        line = lines[i].strip()

        # Detect section headers
        if line.lower() == "contract details":
            collecting_account = False
            in_billing = False
            flush_current_contract()  # just in case (usually None)
            current_contract = {}
            i += 1
            continue

        if line.lower() == "billing data":
            in_billing = True
            # starting billing data for the current contract
            i += 1
            continue

        # New contract ID within contract details (or next contract)
        if line.lower().startswith("contract id:"):
            # Starting a new contract details section (possibly after finishing a previous one)
            if current_contract and current_contract.get("bills"):
                # we hit another "Contract ID" while already had one -> push previous contract and start new
                flush_current_contract()
                current_contract = {}

            key, val = parse_kv_line(line)
            current_contract["contract_id"] = val
            in_billing = False  # we're in details, not billing yet
            i += 1
            continue

        if in_billing:
            # Inside Billing Data: repeated blocks starting with "Invoice Date:"
            if line.lower().startswith("contract id:"):
                # Billing ended; next contract begins
                flush_current_bill()
                flush_current_contract()
                current_contract = {"contract_id": parse_kv_line(line)[1]}
                in_billing = False
                i += 1
                continue

            # A billing record usually starts with "Invoice Date:"
            k, v = parse_kv_line(line)
            if k is None:
                # unexpected line inside billing; skip
                i += 1
                continue

            nk = normalize_key(k)
            if nk == "invoice date":
                # start a new bill; flush previous
                flush_current_bill()
                current_bill = {}
                current_bill["invoice_date_raw"] = v
                i += 1
                continue
            else:
                # Other billing fields; attach to current_bill
                if current_bill is None:
                    # Sometimes data may start mid-block; create one
                    current_bill = {}
                current_bill[nk] = v
                i += 1
                continue

        else:
            # Not in billing; either account-level info or contract detail fields
            k, v = parse_kv_line(line)
            if k is None:
                i += 1
                continue

            nk = normalize_key(k)

            if collecting_account:
                # Store in account_info (first block)
                account_info[nk] = v
            else:
                # contract detail fields
                if current_contract is None:
                    current_contract = {}
                # store well-known fields
                if nk == "point of delivery id":
                    current_contract["pod_id"] = v
                elif nk == "division":
                    current_contract["division"] = v  # EL or GS
                elif nk == "rate category":
                    current_contract["rate_category"] = v
                elif nk == "installation type":
                    current_contract["installation_type"] = v
                elif nk == "move in date":
                    current_contract["move_in_date"] = v
                elif nk == "move out date":
                    current_contract["move_out_date"] = v
                elif nk == "meter type":
                    current_contract["meter_type"] = v
                elif nk == "service type":
                    current_contract["service_type"] = v
                elif nk == "device serial number":
                    current_contract["device_serial_number"] = v
                elif nk == "latitude":
                    current_contract["latitude"] = v
                elif nk == "longitude":
                    current_contract["longitude"] = v
                elif nk == "tps bgs":
                    current_contract["tps_bgs"] = v
                else:
                    # keep any other details in a general dict
                    (current_contract.setdefault("extra", {}))[nk] = v
            i += 1

    # End of scan: flush anything pending
    if in_billing:
        flush_current_bill()
    flush_current_contract()

    # Build a combined bills DataFrame
    rows = []
    for c in contracts:
        division = (c.get("division") or "").strip()
        contract_id = c.get("contract_id")
        for b in c.get("bills", []):
            # Parse dates / numbers
            invoice_dt = parse_date(b.get("invoice_date_raw"), ["%Y-%m-%dT%H:%M:%S", "%m/%d/%Y", "%Y-%m-%d"])
            start_dt = parse_date(b.get("start billing period"), ["%m/%d/%Y", "%Y-%m-%d"])
            end_dt = parse_date(b.get("end billing period"), ["%m/%d/%Y", "%Y-%m-%d"])
            duration = to_int(b.get("bill duration"))
            usage = to_float(b.get("bill usage"))
            amount = to_float(b.get("bill amount"))
            estimate_flag = (b.get("bill estimate flag") or "").strip()
            alloc_raw = b.get("allocation month")
            # Allocation Month may be like "09/2025"; treat as first day of month for grouping
            alloc_dt = parse_date(alloc_raw, ["%m/%Y", "%Y-%m"])

            rows.append({
                "Division": division,
                "Contract ID": contract_id,
                "Invoice Date": invoice_dt,
                "Start": start_dt,
                "End": end_dt,
                "Bill Duration (days)": duration,
                "Usage": usage,
                "Amount": amount,
                "Estimate Flag": estimate_flag,
                "Allocation Month": alloc_dt,
                "Allocation Month (Text)": alloc_raw,
            })

    bills_df = pd.DataFrame(rows)
    # Clean and sort
    if not bills_df.empty:
        bills_df.sort_values(by=["Division", "Allocation Month", "Start", "Invoice Date"], inplace=True, ignore_index=True)

    return account_info, contracts, bills_df

# ---------- Excel writer ----------
def write_excel(account_info, contracts, bills_df, out_path):
    """
    Writes an Excel file with:
      - Summary sheet
      - One sheet per Division with monthly totals and a usage chart
      - A "Bills (All)" sheet with the raw detailed rows
    """
    # Prepare monthly totals per division (sum across multiple contracts if present)
    monthly_tables = {}
    if not bills_df.empty:
        # Use Allocation Month if available; else infer from End date month
        working = bills_df.copy()
        # Fallback: if Allocation Month missing, fallback to End month
        working["Month"] = working["Allocation Month"]
        mask_na = working["Month"].isna() & working["End"].notna()
        working.loc[mask_na, "Month"] = working.loc[mask_na, "End"].apply(lambda d: datetime(d.year, d.month, 1))
        # Drop rows still missing month
        working = working[working["Month"].notna()].copy()

        # Totals by division & month
        monthly = working.groupby(["Division", "Month"], as_index=False).agg(
            Usage=("Usage", "sum"),
            Amount=("Amount", "sum"),
            Bills=("Contract ID", "count"),
        )
        monthly.sort_values(["Division", "Month"], inplace=True)
        for div, grp in monthly.groupby("Division"):
            # Make user-friendly Month label
            grp = grp.copy()
            grp["Month Label"] = grp["Month"].dt.strftime("%Y-%m")
            # Reorder columns
            grp = grp[["Month", "Month Label", "Usage", "Amount", "Bills"]]
            monthly_tables[div] = grp

    # Build Summary info
    acc = account_info or {}

    # Create Excel
    with pd.ExcelWriter(out_path, engine="xlsxwriter", datetime_format="yyyy-mm-dd") as writer:
        wb = writer.book

        # Bills (All)
        if not bills_df.empty:
            df_export = bills_df.copy()
            # Pretty text for Allocation Month
            df_export["Allocation Month"] = df_export["Allocation Month"].dt.strftime("%Y-%m")
            df_export.to_excel(writer, sheet_name="Bills (All)", index=False)

        # Division sheets with charts
        for div, table in monthly_tables.items():
            sheet_name = f"{div.strip()} Usage"
            table.to_excel(writer, sheet_name=sheet_name, index=False)
            ws = writer.sheets[sheet_name]

            # Create a chart (line for Usage)
            chart = wb.add_chart({"type": "line"})
            # Determine data range
            nrows = len(table)
            # Excel ranges are 1-indexed for rows in formulas (header row at 1)
            # Columns: A Month, B Month Label, C Usage, D Amount, E Bills
            # Categories = Month Label (column B)
            cat_range = f"='{sheet_name}'!$B$2:$B${nrows+1}"
            val_range = f"='{sheet_name}'!$C$2:$C${nrows+1}"
            chart.add_series({
                "name": "Usage",
                "categories": cat_range,
                "values": val_range,
            })
            chart.set_title({"name": f"{div} Monthly Usage"})
            chart.set_x_axis({"name": "Month"})
            chart.set_y_axis({"name": "Usage (kWh)" if div.upper() == "EL" else "Usage (Therms)"})
            chart.set_legend({"position": "bottom"})

            # Insert chart
            ws.insert_chart("G2", chart, {"x_scale": 1.4, "y_scale": 1.4})

            # Optional: format numbers
            usage_format = wb.add_format({"num_format": "#,##0.00"})
            amount_format = wb.add_format({"num_format": "$#,##0.00"})
            ws.set_column("C:C", 14, usage_format)
            ws.set_column("D:D", 14, amount_format)
            ws.set_column("A:B", 14)
            ws.set_column("E:E", 10)

        # Summary sheet
        wsname = "Summary"
        ws = wb.add_worksheet(wsname)

        bold = wb.add_format({"bold": True})
        h1 = wb.add_format({"bold": True, "font_size": 14})
        label = wb.add_format({"bold": True, "align": "left"})
        money = wb.add_format({"num_format": "$#,##0.00"})
        num = wb.add_format({"num_format": "#,##0.00"})

        # NEW: highlight formats for the annualized 12-month usage column
        annual_header_fmt = wb.add_format({"bold": True, "bg_color": "#FFF2CC"})  # light yellow highlight
        annual_value_fmt = wb.add_format({"bold": True, "bg_color": "#FFF2CC", "num_format": "#,##0.00"})

        row = 0
        ws.write(row, 0, "Account Summary", h1); row += 2

        # Common account fields if present
        summary_pairs = [
            ("Business Partner Number", acc.get("business partner number", "")),
            ("First Name", acc.get("first name", "")),
            ("Last Name", acc.get("last name", "")),
            ("Email", acc.get("email", "")),
            ("Contract Account Number", acc.get("contract account number", "")),
            ("Contract Account Name", acc.get("contract account name", "")),
            ("Mail Address Line 1", acc.get("mail address line 1", "")),
            ("Mail Address Line 2", acc.get("mail address line 2", "")),
            ("City", acc.get("city", "")),
            ("State", acc.get("state", "")),
            ("Postal Code", acc.get("postal code", "")),
            ("Has My Account", acc.get("has my account", "")),
            ("Auto Payment", acc.get("auto payment", "")),
            ("Paperless Bill", acc.get("paperless bill", "")),
            ("My Alerts", acc.get("my alerts", "")),
            ("EPP", acc.get("epp", "")),
            ("Low Income", acc.get("low income", "")),
        ]
        for k, v in summary_pairs:
            ws.write(row, 0, k, label)
            ws.write(row, 1, v)
            row += 1

        row += 1
        ws.write(row, 0, "Contracts", h1); row += 2
        ws.write_row(row, 0, ["Division", "Contract ID", "POD", "Rate Category", "Move In", "Move Out", "Service Type", "Meter Type"]); row += 1
        for c in contracts:
            ws.write_row(row, 0, [
                c.get("division", ""),
                c.get("contract_id", ""),
                c.get("pod_id", ""),
                c.get("rate_category", ""),
                c.get("move_in_date", ""),
                c.get("move_out_date", ""),
                c.get("service_type", ""),
                c.get("meter_type", "")
            ])
            row += 1

        row += 2
        ws.write(row, 0, "Division Totals (All Time in File)", h1); row += 2

        # UPDATED: add the new column after Total Amount
        headers = ["Division", "Months", "Total Usage", "Total Amount", "12-Month Usage (Annualized)"]
        ws.write(row, 0, headers[0])
        ws.write(row, 1, headers[1])
        ws.write(row, 2, headers[2])
        ws.write(row, 3, headers[3])
        ws.write(row, 4, headers[4], annual_header_fmt)
        row += 1

        if not bills_df.empty:
            for div, grp in bills_df.groupby("Division"):
                # Months count: prefer Allocation Month, fallback to End month
                alloc_months = int(grp["Allocation Month"].dropna().nunique())
                if alloc_months > 0:
                    months = alloc_months
                else:
                    end_months = int(grp["End"].dropna().apply(lambda d: (d.year, d.month)).nunique())
                    months = end_months if end_months > 0 else 0

                total_usage = float(grp["Usage"].sum()) if grp["Usage"].notna().any() else 0.0
                total_amount = float(grp["Amount"].sum()) if grp["Amount"].notna().any() else 0.0

                # NEW: annualized 12-month usage = (total_usage / months) * 12
                annualized_12 = (total_usage / months) * 12.0 if months > 0 else None

                ws.write(row, 0, div)
                ws.write(row, 1, months if months > 0 else "")

                # Write totals with number formats
                ws.write_number(row, 2, total_usage, num)
                ws.write_number(row, 3, total_amount, money)

                # Write annualized value bold + highlighted (or blank if not computable)
                if annualized_12 is None:
                    ws.write(row, 4, "", annual_value_fmt)
                else:
                    ws.write_number(row, 4, annualized_12, annual_value_fmt)

                row += 1
        else:
            ws.write(row, 0, "No billing rows parsed.")

        ws.set_column("A:A", 18)
        ws.set_column("B:B", 22)
        ws.set_column("C:C", 18)
        ws.set_column("D:D", 18)
        ws.set_column("E:E", 26)  # new column width for annualized usage

    return out_path

# ---------- GUI App ----------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("980x680")

        self.style = ttk.Style(self)
        try:
            self.style.theme_use("clam")
        except:
            pass

        header = ttk.Label(self, text="Paste utility data below, then click Process & Save…", font=("Segoe UI", 12, "bold"))
        header.pack(padx=12, pady=(12, 6), anchor="w")

        hint = ttk.Label(self, text="Tips: Include the Contract Details sections and Billing Data blocks for each division (EL/GS).")
        hint.pack(padx=12, pady=(0, 8), anchor="w")

        self.text = ScrolledText(self, wrap="word", font=("Consolas", 10))
        self.text.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        btn_frame = ttk.Frame(self)
        btn_frame.pack(fill="x", padx=12, pady=(0, 12))

        self.btn_process = ttk.Button(btn_frame, text="Process & Save…", command=self.on_process)
        self.btn_process.pack(side="left")

        self.btn_clear = ttk.Button(btn_frame, text="Clear", command=lambda: self.text.delete("1.0", "end"))
        self.btn_clear.pack(side="left", padx=(8,0))

    def on_process(self):
        raw_text = self.text.get("1.0", "end").strip()
        if not raw_text:
            messagebox.showwarning("No input", "Please paste the utility text first.")
            return

        # Parse
        try:
            account_info, contracts, bills_df = parse_utility_text(raw_text)
        except Exception as e:
            messagebox.showerror("Parse error", f"An error occurred while parsing:\n{e}")
            return

        if bills_df is None or bills_df.empty:
            proceed = messagebox.askyesno(
                "No bills found",
                "No billing rows were parsed. Do you want to continue and save a Summary-only workbook?"
            )
            if not proceed:
                return

        # Choose save path
        out_path = filedialog.asksaveasfilename(
            title="Save Excel Report As",
            defaultextension=".xlsx",
            initialfile=DEFAULT_FILENAME,
            filetypes=[("Excel Workbook", "*.xlsx")]
        )
        if not out_path:
            return

        # Write Excel
        try:
            write_excel(account_info, contracts, bills_df, out_path)
        except Exception as e:
            messagebox.showerror("Write error", f"Could not write Excel file:\n{e}")
            return

        messagebox.showinfo("Done", f"Excel report saved:\n{out_path}")

# ---------- Entry ----------
if __name__ == "__main__":
    try:
        App().mainloop()
    except Exception as exc:
        print(f"Fatal error: {exc}", file=sys.stderr)
        sys.exit(1)
