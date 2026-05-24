"""Generate sample input Excel files for demo purposes."""
import io
import pandas as pd
import numpy as np


def make_sample_actual_wide() -> bytes:
    """Wide format: accounts as rows, months as columns."""
    np.random.seed(42)
    accounts = [
        ("4000", "Revenue - Products"),
        ("4100", "Revenue - Services"),
        ("5000", "Cost of Goods Sold"),
        ("6000", "Salaries & Wages"),
        ("6100", "Rent & Occupancy"),
        ("6200", "Marketing & Advertising"),
        ("6300", "IT & Technology"),
        ("7000", "Depreciation"),
        ("8000", "Interest Expense"),
    ]
    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
              "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    rows = []
    for code, desc in accounts:
        row = {"Dept": "Finance", "GL Account": code, "Account Description": desc,
               "Cost Center": "CC-001", "Year": 2026}
        sign = 1 if code.startswith("4") else -1
        base = np.random.uniform(50000, 500000)
        for m in months:
            row[m] = round(base * sign * np.random.uniform(0.85, 1.15), 2)
        rows.append(row)

    df = pd.DataFrame(rows)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as w:
        df.to_excel(w, sheet_name="FY26 Actual", index=False)
    buf.seek(0)
    return buf.read()


def make_sample_budget_long() -> bytes:
    """Long format: each row is Entity/Dept/Account/Month/Amount."""
    np.random.seed(99)
    entities = ["MENA HQ", "UAE", "KSA"]
    depts = ["Operations", "Finance", "Sales", "HR"]
    accounts = ["Revenue", "COGS", "Salaries", "Rent", "Marketing", "IT Costs"]
    months = list(range(1, 13))

    rows = []
    for entity in entities:
        for dept in depts:
            for acc in accounts:
                for month in months:
                    rows.append({
                        "Business Unit": entity,
                        "Department Name": dept,
                        "Account": acc,
                        "Period": month,
                        "FY": 2026,
                        "Value": round(np.random.uniform(-200000, 800000), 2),
                        "CCY": "USD",
                    })

    df = pd.DataFrame(rows)
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as w:
        df.to_excel(w, sheet_name="BUD", index=False)
        # Also add a mapping sheet
        mapping = pd.DataFrame({
            "Source Account": accounts,
            "Standard Account": accounts,
            "BS/PL": ["PL", "PL", "PL", "PL", "PL", "PL"],
            "Category": ["Revenue", "COGS", "OpEx", "OpEx", "OpEx", "OpEx"],
        })
        mapping.to_excel(w, sheet_name="Mapping", index=False)
    buf.seek(0)
    return buf.read()


def make_sample_multi_sheet() -> bytes:
    """Workbook with both Actual and Budget on separate sheets."""
    np.random.seed(7)
    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]
    accounts = ["Sales Revenue", "Other Income", "Staff Costs",
                "Admin Expenses", "Finance Charges"]

    act_rows, bud_rows = [], []
    for acc in accounts:
        act_row = {"Account Code": f"ACC-{accounts.index(acc)+1:03d}",
                   "Account Name": acc, "Department": "Group"}
        bud_row = act_row.copy()
        for m in months:
            act_row[m] = round(np.random.uniform(10000, 300000), 2)
            bud_row[m] = round(np.random.uniform(10000, 300000), 2)
        act_rows.append(act_row)
        bud_rows.append(bud_row)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as w:
        pd.DataFrame(act_rows).to_excel(w, sheet_name="Actuals", index=False)
        pd.DataFrame(bud_rows).to_excel(w, sheet_name="Budget", index=False)
    buf.seek(0)
    return buf.read()
