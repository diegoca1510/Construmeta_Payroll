# Construmeta_Payroll

Python payroll processing script for Construmeta employees.

## Setup

```bash
pip install -r requirements.txt
```

Place `Construmeta All Employee.xlsx` in the repository root. The workbook must contain a
sheet named `Raw Data` with the employee columns expected by `payroll.py`.

## Run

```bash
python payroll.py
```

The script initializes `/opt/payroll/construmeta.db` and synchronizes employee data from the
Excel workbook. Uncomment `run_payroll(...)` in `payroll.py` and provide the payroll dates,
month, and period (1 or 2) when processing a payroll.