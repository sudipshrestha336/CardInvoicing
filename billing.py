"""
Credit Card Billing Portal  (Python + CustomTkinter)
----------------------------------------------------
Reads a raw card-issuance Excel file, keeps only the relevant columns
(CARDSTATUS, CREATETIME, CLOSE_DATE, INSTITUTION, MOBILE_NO), and produces
a per-institution billing summary for a chosen billing period.

Install:  pip install customtkinter pandas openpyxl
Run:      python card_billing_portal.py

BILLING RULES (as specified)
  age_days   = billing_end_date - CREATETIME
  year_no    = ceil(age_days / 365), minimum 1
  year_no==1 -> ONBOARDING charge   (age_days <= 365)
  year_no>=2 -> ANNUAL AMC charge   (366-730 = yr 2, 731-1095 = yr 3, ...)

  Example: created 12/01/2025, billing end 01/13/2027 -> 408 days -> year 2 -> AMC

CUSTOMER KEY
  A mobile number belongs to ONE customer per institution, but the same
  mobile number may exist in several institutions. So the unique key is
  (INSTITUTION, MOBILE_NO). If a customer has several cards, only the
  earliest eligible card is billed (option can be switched off in the UI).

ELIGIBILITY (card is billable if all are true)
  - CREATETIME <= billing end date
  - Not closed before billing start (CLOSE_DATE empty or >= billing start)
  - CARDSTATUS is one of the statuses ticked in the UI
"""

import math
import re
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

import customtkinter as ctk
import pandas as pd

# Only these columns are read from the raw file; everything else is ignored.
REQUIRED_COLS = ["CARDSTATUS", "CREATETIME", "CLOSE_DATE", "INSTITUTION", "MOBILE_NO"]
DATE_FMT = "%m/%d/%Y"
DAYS_PER_YEAR = 365


# --------------------------------------------------------------------------
# Business logic (kept free of UI code so it can be tested separately)
# --------------------------------------------------------------------------
def load_raw_file(path: str) -> pd.DataFrame:
    """Read only the relevant columns and clean them."""
    header = pd.read_excel(path, nrows=0)
    header.columns = [str(c).strip().upper() for c in header.columns]
    missing = [c for c in REQUIRED_COLS if c not in header.columns]
    if missing:
        raise ValueError(f"Missing required column(s): {', '.join(missing)}")

    # Match original header text case-insensitively, read just what we need.
    original = {str(c).strip().upper(): c for c in pd.read_excel(path, nrows=0).columns}
    df = pd.read_excel(
        path,
        usecols=[original[c] for c in REQUIRED_COLS],
        dtype={original["MOBILE_NO"]: str},  # keep leading zeros
    )
    df.columns = [str(c).strip().upper() for c in df.columns]

    df["CARDSTATUS"] = df["CARDSTATUS"].astype(str).str.strip().str.upper()
    df["INSTITUTION"] = df["INSTITUTION"].astype(str).str.strip()
    df["MOBILE_NO"] = (
        df["MOBILE_NO"].astype(str).str.strip().str.replace(r"\.0$", "", regex=True)
    )
    df["CREATETIME"] = pd.to_datetime(df["CREATETIME"], errors="coerce").dt.normalize()
    df["CLOSE_DATE"] = pd.to_datetime(df["CLOSE_DATE"], errors="coerce").dt.normalize()

    # Drop rows that cannot be billed at all (no creation date / institution / mobile)
    df = df.dropna(subset=["CREATETIME"])
    df = df[(df["INSTITUTION"] != "") & (df["INSTITUTION"].str.lower() != "nan")]
    df = df[(df["MOBILE_NO"] != "") & (df["MOBILE_NO"].str.lower() != "nan")]
    return df.reset_index(drop=True)


def compute_billing(
    df: pd.DataFrame,
    bill_from: datetime,
    bill_to: datetime,
    statuses: list,
    onboarding_fee: float,
    amc_fee: float,
    one_per_customer: bool = True,
):
    """Return (detail_df, summary_df) for the billing period."""
    bill_from = pd.Timestamp(bill_from)
    bill_to = pd.Timestamp(bill_to)

    d = df.copy()

    # --- eligibility filters ---
    d = d[d["CREATETIME"] <= bill_to]
    d = d[d["CLOSE_DATE"].isna() | (d["CLOSE_DATE"] >= bill_from)]
    d = d[d["CARDSTATUS"].isin([s.upper() for s in statuses])]

    # --- one billable card per (institution, mobile) ---
    if one_per_customer:
        d = d.sort_values("CREATETIME").drop_duplicates(
            subset=["INSTITUTION", "MOBILE_NO"], keep="first"
        )

    # --- age and charge type ---
    d["AGE_DAYS"] = (bill_to - d["CREATETIME"]).dt.days
    d["YEAR_NO"] = d["AGE_DAYS"].apply(
        lambda x: max(1, math.ceil(x / DAYS_PER_YEAR))
    )
    d["CHARGE_TYPE"] = d["YEAR_NO"].apply(
        lambda y: "ONBOARDING" if y == 1 else "AMC"
    )
    d["CHARGE_AMOUNT"] = d["CHARGE_TYPE"].map(
        {"ONBOARDING": onboarding_fee, "AMC": amc_fee}
    )

    d = d.sort_values(["INSTITUTION", "CREATETIME", "MOBILE_NO"]).reset_index(drop=True)

    # --- summary per institution ---
    if d.empty:
        summary = pd.DataFrame(
            columns=[
                "INSTITUTION", "ONBOARDING_COUNT", "ONBOARDING_AMOUNT",
                "AMC_COUNT", "AMC_AMOUNT", "TOTAL_CARDS", "TOTAL_AMOUNT",
            ]
        )
    else:
        piv = d.pivot_table(
            index="INSTITUTION",
            columns="CHARGE_TYPE",
            values="CHARGE_AMOUNT",
            aggfunc=["count", "sum"],
            fill_value=0,
        )
        summary = pd.DataFrame(index=piv.index)
        for ctype in ("ONBOARDING", "AMC"):
            summary[f"{ctype}_COUNT"] = (
                piv[("count", ctype)] if ("count", ctype) in piv.columns else 0
            )
            summary[f"{ctype}_AMOUNT"] = (
                piv[("sum", ctype)] if ("sum", ctype) in piv.columns else 0
            )
        summary["TOTAL_CARDS"] = summary["ONBOARDING_COUNT"] + summary["AMC_COUNT"]
        summary["TOTAL_AMOUNT"] = summary["ONBOARDING_AMOUNT"] + summary["AMC_AMOUNT"]
        summary = summary.reset_index()
        summary = summary[
            ["INSTITUTION", "ONBOARDING_COUNT", "ONBOARDING_AMOUNT",
             "AMC_COUNT", "AMC_AMOUNT", "TOTAL_CARDS", "TOTAL_AMOUNT"]
        ]
        total = {"INSTITUTION": "GRAND TOTAL"}
        for c in summary.columns[1:]:
            total[c] = summary[c].sum()
        summary = pd.concat([summary, pd.DataFrame([total])], ignore_index=True)

    return d, summary


def parse_date(text: str) -> datetime:
    text = text.strip()
    if not re.fullmatch(r"\d{1,2}/\d{1,2}/\d{4}", text):
        raise ValueError(f"'{text}' is not a valid date. Use MM/DD/YYYY.")
    return datetime.strptime(text, DATE_FMT)


# --------------------------------------------------------------------------
# UI
# --------------------------------------------------------------------------
class BillingPortal(ctk.CTk):
    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("system")
        ctk.set_default_color_theme("blue")
        self.title("Credit Card Billing Portal")
        self.geometry("1150x760")
        self.minsize(950, 650)

        self.raw_df = None
        self.detail_df = None
        self.summary_df = None
        self.status_vars = {}

        self._build_ui()

    # ---------- layout ----------
    def _build_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        # Row 0: file picker
        top = ctk.CTkFrame(self)
        top.grid(row=0, column=0, sticky="ew", padx=12, pady=(12, 6))
        top.grid_columnconfigure(1, weight=1)
        ctk.CTkButton(top, text="Load Excel file", width=140,
                      command=self.on_load).grid(row=0, column=0, padx=10, pady=10)
        self.file_label = ctk.CTkLabel(top, text="No file loaded", anchor="w")
        self.file_label.grid(row=0, column=1, sticky="ew", padx=6)

        # Row 1: billing parameters
        params = ctk.CTkFrame(self)
        params.grid(row=1, column=0, sticky="ew", padx=12, pady=6)

        ctk.CTkLabel(params, text="Billing from (MM/DD/YYYY)").grid(
            row=0, column=0, padx=10, pady=(10, 0), sticky="w")
        ctk.CTkLabel(params, text="Billing to (MM/DD/YYYY)").grid(
            row=0, column=1, padx=10, pady=(10, 0), sticky="w")
        ctk.CTkLabel(params, text="Onboarding fee").grid(
            row=0, column=2, padx=10, pady=(10, 0), sticky="w")
        ctk.CTkLabel(params, text="Annual AMC fee").grid(
            row=0, column=3, padx=10, pady=(10, 0), sticky="w")
        ctk.CTkLabel(params, text="Card statuses to bill").grid(
            row=0, column=4, padx=10, pady=(10, 0), sticky="w")

        self.from_entry = ctk.CTkEntry(params, width=150, placeholder_text="12/14/2026")
        self.from_entry.grid(row=1, column=0, padx=10, pady=(0, 10))
        self.to_entry = ctk.CTkEntry(params, width=150, placeholder_text="01/13/2027")
        self.to_entry.grid(row=1, column=1, padx=10, pady=(0, 10))
        self.onb_entry = ctk.CTkEntry(params, width=110)
        self.onb_entry.insert(0, "0")
        self.onb_entry.grid(row=1, column=2, padx=10, pady=(0, 10))
        self.amc_entry = ctk.CTkEntry(params, width=110)
        self.amc_entry.insert(0, "0")
        self.amc_entry.grid(row=1, column=3, padx=10, pady=(0, 10))

        status_frame = ctk.CTkFrame(params, fg_color="transparent")
        status_frame.grid(row=1, column=4, padx=10, pady=(0, 10), sticky="w")
        for i, s in enumerate(["ACTIVE", "BLOCKED", "CLOSED"]):
            var = ctk.BooleanVar(value=True)
            self.status_vars[s] = var
            ctk.CTkCheckBox(status_frame, text=s.title(), variable=var,
                            width=20).grid(row=0, column=i, padx=4)

        self.dedupe_var = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            params,
            text="Bill one card per customer (Institution + Mobile No.)",
            variable=self.dedupe_var,
        ).grid(row=2, column=0, columnspan=3, padx=10, pady=(0, 10), sticky="w")

        btns = ctk.CTkFrame(params, fg_color="transparent")
        btns.grid(row=2, column=3, columnspan=3, padx=10, pady=(0, 10), sticky="e")
        ctk.CTkButton(btns, text="Calculate billing", width=150,
                      command=self.on_calculate).pack(side="left", padx=5)
        ctk.CTkButton(btns, text="Export to Excel", width=150, fg_color="#2e7d32",
                      hover_color="#1b5e20", command=self.on_export).pack(side="left", padx=5)

        # Row 2: tabs with results
        self.tabs = ctk.CTkTabview(self)
        self.tabs.grid(row=2, column=0, sticky="nsew", padx=12, pady=6)
        self.tabs.add("Summary by institution")
        self.tabs.add("Card detail")
        self.summary_tree = self._make_tree(self.tabs.tab("Summary by institution"))
        self.detail_tree = self._make_tree(self.tabs.tab("Card detail"))

        # Row 3: status bar
        self.status = ctk.CTkLabel(self, text="Load an Excel file to begin.", anchor="w")
        self.status.grid(row=3, column=0, sticky="ew", padx=14, pady=(0, 10))

    def _make_tree(self, parent):
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(0, weight=1)
        tree = ttk.Treeview(parent, show="headings")
        ysb = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
        xsb = ttk.Scrollbar(parent, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")
        return tree

    def _fill_tree(self, tree, df):
        tree.delete(*tree.get_children())
        tree["columns"] = list(df.columns)
        for c in df.columns:
            tree.heading(c, text=c)
            tree.column(c, width=130, anchor="center")
        # Show at most 5,000 detail rows on screen; the Excel export has them all.
        for _, row in df.head(5000).iterrows():
            vals = []
            for v in row:
                if isinstance(v, pd.Timestamp):
                    vals.append(v.strftime(DATE_FMT))
                elif pd.isna(v):
                    vals.append("")
                else:
                    vals.append(v)
            tree.insert("", "end", values=vals)

    # ---------- actions ----------
    def on_load(self):
        path = filedialog.askopenfilename(
            title="Select raw credit card file",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xls")],
        )
        if not path:
            return
        try:
            self.status.configure(text="Loading file...")
            self.update_idletasks()
            self.raw_df = load_raw_file(path)
        except Exception as e:
            messagebox.showerror("Could not load file", str(e))
            self.status.configure(text="Load failed.")
            return
        self.file_label.configure(text=path)
        n_cust = self.raw_df[["INSTITUTION", "MOBILE_NO"]].drop_duplicates().shape[0]
        self.status.configure(
            text=f"Loaded {len(self.raw_df):,} cards | {n_cust:,} unique customers "
                 f"| {self.raw_df['INSTITUTION'].nunique()} institutions"
        )

    def on_calculate(self):
        if self.raw_df is None:
            messagebox.showwarning("No data", "Please load an Excel file first.")
            return
        try:
            bill_from = parse_date(self.from_entry.get())
            bill_to = parse_date(self.to_entry.get())
            if bill_to < bill_from:
                raise ValueError("Billing 'to' date cannot be before the 'from' date.")
            onb = float(self.onb_entry.get() or 0)
            amc = float(self.amc_entry.get() or 0)
        except ValueError as e:
            messagebox.showerror("Invalid input", str(e))
            return

        statuses = [s for s, v in self.status_vars.items() if v.get()]
        if not statuses:
            messagebox.showwarning("No status", "Select at least one card status.")
            return

        self.detail_df, self.summary_df = compute_billing(
            self.raw_df, bill_from, bill_to, statuses, onb, amc,
            one_per_customer=self.dedupe_var.get(),
        )
        self._fill_tree(self.summary_tree, self.summary_df)
        self._fill_tree(self.detail_tree, self.detail_df)
        self.status.configure(
            text=f"Billing {bill_from:%m/%d/%Y} to {bill_to:%m/%d/%Y}: "
                 f"{len(self.detail_df):,} billable cards."
        )

    def on_export(self):
        if self.detail_df is None:
            messagebox.showwarning("Nothing to export", "Run 'Calculate billing' first.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
            initialfile=f"billing_{datetime.now():%Y%m%d}.xlsx",
        )
        if not path:
            return
        try:
            with pd.ExcelWriter(path, engine="openpyxl", date_format="MM/DD/YYYY",
                                datetime_format="MM/DD/YYYY") as xw:
                self.summary_df.to_excel(xw, "Summary", index=False)
                self.detail_df.to_excel(xw, "Detail", index=False)
                for ws in xw.book.worksheets:
                    for col in ws.columns:
                        width = max(len(str(c.value)) if c.value is not None else 0
                                    for c in col) + 3
                        ws.column_dimensions[col[0].column_letter].width = min(width, 40)
            messagebox.showinfo("Exported", f"Saved to:\n{path}")
        except Exception as e:
            messagebox.showerror("Export failed", str(e))


if __name__ == "__main__":
    BillingPortal().mainloop()