# Card Billing Portal

A desktop portal (Python + CustomTkinter) for credit card manufacturers to bill partner banks.
It reads the raw card-issuance Excel file, applies the onboarding / annual AMC rules for a
chosen billing period, and shows a per-bank summary and a per-card detail list with a remark
explaining every charge (or why there is none). Results can be exported to Excel.

## Features
- Load the raw issuance file (`.xlsx`); only the relevant columns are read
- Enter billing **from** and **to** dates, onboarding fee and annual AMC fee
- Status filter built from the statuses actually in the file (ACTIVE, BLOCKED, CLOSED, NEW, ...)
- Summary by institution (counts and amounts) with a grand total
- Detail list of **every** card with `DATE_DIFF`, `CHARGE_TYPE`, `CHARGE_AMOUNT` and `REMARKS`
- One-click export to Excel (Summary + Detail sheets)

## Install & run
```bash
git clone <your-repo-url>
cd card-billing-portal
python -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python card_billing_portal.py
```
Python 3.9+ with Tkinter is required (included with the python.org installers; on Debian/Ubuntu: `sudo apt install python3-tk`).

Try it with fake data: `python make_sample_data.py`, then load `sample_data/sample_cards.xlsx`
and bill **11/14/2026 to 12/14/2026**.

## Input file
The raw file may contain any columns, e.g.
`CREATETIME, CLOSE_DATE, CARD_AGE, INSTITUTION, MOBILE_NO, EMAIL, ACCOUNTNUMBER`

Only these five are used (all other columns, including PAN and EMAIL, are never loaded):

| Column | Meaning |
|---|---|
| `CARDSTATUS` | e.g. ACTIVE, BLOCKED, CLOSED, NEW |
| `CREATETIME` | card creation date |
| `CLOSE_DATE` | card closed date (blank if open) |
| `INSTITUTION` | bank name |
| `MOBILE_NO` | customer identifier |

## Billing rules
The billing period is `[from, to]`, **both dates inclusive**.
`DATE_DIFF` = billing end date - `CREATETIME` (shown for reference).

| Charge | When it applies |
|---|---|
| **ONBOARDING** | `CREATETIME` falls inside the billing period (so `DATE_DIFF` <= 365) |
| **AMC** | An anniversary, `CREATETIME + 365 x n` days (n = 1, 2, 3, ...), falls inside the billing period |
| **NONE** | Neither applies; `REMARKS` gives the reason |

A card is also **not billed** when:
- its status is not ticked in the UI,
- it was closed before the billing start date, or before its charge date,
- it was created after the billing end date,
- (optional) another card of the same customer is already billed.

**Customer key** = `INSTITUTION` + `MOBILE_NO`. A mobile number belongs to one customer per bank;
the same number at two banks is two customers. With "Bill one card per customer" ticked, only the
earliest charged card per customer is billed.

**Example** - billing 11/14/2026 to 12/14/2026:

| Created | Result |
|---|---|
| 2024-04-29 | No charge (anniversaries 2025-04-29, 2026-04-29 are outside the period) |
| 2024-11-29 | AMC (2nd anniversary 2026-11-29 is inside the period; 745 days) |
| 2026-12-13 | Onboarding (created inside the period) |

## Project layout
```
billing.py              billing rules (no UI dependencies)
card_billing_portal.py  CustomTkinter UI
make_sample_data.py     generates a fake input file
tests/test_billing.py   unit tests (pytest)
```
Run the tests: `python -m pytest -q`

## Data protection
Raw card files contain PAN, mobile numbers, emails and account numbers. **Do not commit them.**
`.gitignore` blocks `*.xlsx`, `*.xls` and `*.csv` everywhere except `sample_data/`.
Use only fake data in this repository.
