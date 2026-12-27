
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font

BASE = Path(__file__).parent
INPUT = BASE / "inputs"
OUTPUT = BASE / "outputs"

OUTPUT.mkdir(exist_ok=True)

REQUIRED = [
    "order_id", "date", "region", "category",
    "quantity", "unit_price", "unit_cost", "returned"
]


# 1. LOAD AND VALIDATE DATA
def validate_data(df):

    missing_columns = [c for c in REQUIRED if c not in df.columns]

    if missing_columns:
        raise ValueError(f"Missing columns: {missing_columns}")

    if df.empty:
        raise ValueError("Input file is empty.")

    df = df.copy()

    df["date"] = pd.to_datetime(df["date"], errors="coerce")

    numeric_columns = [
        "quantity", "unit_price", "unit_cost", "returned"
    ]

    for col in numeric_columns:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    if df[REQUIRED].isnull().any().any():
        raise ValueError("Missing or invalid values detected.")

    if (df["quantity"] <= 0).any():
        raise ValueError("Quantity must be greater than zero.")

    if (df[["unit_price", "unit_cost"]] < 0).any().any():
        raise ValueError("Price and cost cannot be negative.")

    if not df["returned"].isin([0, 1]).all():
        raise ValueError("Returned must contain only 0 or 1.")

    return df


def load_data():

    files = [
        p for p in INPUT.glob("*.csv")
        if "clean" in p.stem.lower()
    ]

    if not files:
        raise FileNotFoundError(
            "Cleaned CSV not found in inputs folder."
        )

    df = pd.read_csv(files[0])

    return validate_data(df), files[0].name


# 2. CALCULATE SALES AND PROFIT
def analyse(df):

    df = df.copy()

    df["month"] = df["date"].dt.strftime("%b %Y")

    df["sales"] = df["quantity"] * df["unit_price"]

    df["cost"] = df["quantity"] * df["unit_cost"]

    valid_sales = df[df["returned"] == 0].copy()

    valid_sales["net_sales"] = valid_sales["sales"]

    valid_sales["gross_profit"] = (
        valid_sales["sales"] - valid_sales["cost"]
    )

    total_sales = valid_sales["net_sales"].sum()
    total_profit = valid_sales["gross_profit"].sum()

    kpis = {
        "Valid transactions": len(df),
        "Returned transactions": int(df["returned"].sum()),
        "Net sales": total_sales,
        "Total cost": valid_sales["cost"].sum(),
        "Gross profit": total_profit,
        "Gross margin": (
            total_profit / total_sales if total_sales else None
        ),
        "Return rate": df["returned"].mean()
    }

    def make_summary(columns):

        sales = (
            valid_sales.groupby(columns)
            .agg(
                net_sales=("net_sales", "sum"),
                gross_profit=("gross_profit", "sum")
            )
            .reset_index()
        )

        counts = (
            df.groupby(columns)
            .agg(
                total_transactions=("order_id", "count"),
                returned_transactions=("returned", "sum")
            )
            .reset_index()
        )

        result = sales.merge(
            counts, on=columns, how="outer"
        )

        result["margin_pct"] = (
            result["gross_profit"] / result["net_sales"]
        )

        result["return_rate"] = (
            result["returned_transactions"] /
            result["total_transactions"]
        )

        return result.fillna(0)

    overall = make_summary(["month", "region", "category"])
    monthly = make_summary(["month"])
    regional = make_summary(["region"])
    category = make_summary(["category"])

    return kpis, overall, monthly, regional, category


# 3. CREATE EXCEL WORKBOOK
def write_workbook(kpis, overall, monthly, regional, category):

    templates = list(INPUT.glob("*.xlsx"))

    if not templates:
        raise FileNotFoundError(
            "Excel analysis template not found."
        )

    wb = load_workbook(templates[0])

    ws = wb["Template"]

    for row in ws.iter_rows(min_row=4):
        for cell in row:
            cell.value = None

    for r, record in enumerate(
        overall.to_dict("records"), start=4
    ):

        values = [
            record["month"],
            record["region"],
            record["category"],
            record["net_sales"],
            record["gross_profit"],
            record["margin_pct"],
            record["return_rate"]
        ]

        for c, value in enumerate(values, start=1):
            ws.cell(r, c).value = value

    sheets = {
        "KPI Summary": pd.DataFrame(
            list(kpis.items()), columns=["Metric", "Value"]
        ),
        "Monthly Summary": monthly,
        "Regional Summary": regional,
        "Category Summary": category
    }

    for name, data in sheets.items():

        if name in wb.sheetnames:
            del wb[name]

        sheet = wb.create_sheet(name)

        sheet.append(list(data.columns))

        for record in data.itertuples(index=False, name=None):
            sheet.append(list(record))

    for sheet in wb.worksheets:

        for cell in sheet[1]:
            cell.font = Font(bold=True)

        if sheet.title == "Template":
            for cell in sheet[3]:
                cell.font = Font(bold=True)

        sheet.freeze_panes = "A2"

    path = OUTPUT / "sales_analysis.xlsx"

    wb.save(path)

    return path


# 4. RUN REAL VALIDATION TESTS
def run_validation(df, kpis):

    results = []

    # T01: Normal input
    try:
        checked = validate_data(df.copy())

        passed = (
            len(checked) == 483
            and abs(kpis["Net sales"] - 699180.00) < 0.01
            and abs(kpis["Gross profit"] - 244662.88) < 0.01
        )

        results.append({
            "test_id": "T01",
            "test": "Normal cleaned input",
            "expected": "483 rows and expected financial totals",
            "observed": (
                f"{len(checked)} rows; "
                f"sales {kpis['Net sales']:.2f}; "
                f"profit {kpis['Gross profit']:.2f}"
            ),
            "pass_fail": "PASS" if passed else "FAIL",
            "evidence": "Actual cleaned dataset validation"
        })

    except ValueError as error:

        results.append({
            "test_id": "T01",
            "test": "Normal cleaned input",
            "expected": "Valid dataset accepted",
            "observed": str(error),
            "pass_fail": "FAIL",
            "evidence": "Actual validation function"
        })

    # T02: Empty input
    try:
        validate_data(pd.DataFrame(columns=REQUIRED))
        observed = "Empty input accepted"
        status = "FAIL"

    except ValueError as error:
        observed = str(error)
        status = "PASS"

    results.append({
        "test_id": "T02",
        "test": "Empty input",
        "expected": "Empty input rejected",
        "observed": observed,
        "pass_fail": status,
        "evidence": "Actual validation function"
    })

    # T03: Negative quantity
    try:
        invalid = df.copy()
        invalid.loc[invalid.index[0], "quantity"] = -1

        validate_data(invalid)

        observed = "Negative quantity accepted"
        status = "FAIL"

    except ValueError as error:
        observed = str(error)
        status = "PASS"

    results.append({
        "test_id": "T03",
        "test": "Negative quantity",
        "expected": "Negative quantity rejected",
        "observed": observed,
        "pass_fail": status,
        "evidence": "Actual validation function"
    })

    pd.DataFrame(results).to_csv(
        OUTPUT / "validation_results.csv",
        index=False
    )

    return results


# 5. CHECK TOTAL RECONCILIATION
def check_reconciliation(kpis, overall):

    sales_match = abs(
        overall["net_sales"].sum() - kpis["Net sales"]
    ) < 0.01

    profit_match = abs(
        overall["gross_profit"].sum() - kpis["Gross profit"]
    ) < 0.01

    result = {
        "sales_reconciliation": "PASS" if sales_match else "FAIL",
        "profit_reconciliation": "PASS" if profit_match else "FAIL"
    }

    pd.DataFrame(
        list(result.items()),
        columns=["Check", "Result"]
    ).to_csv(
        OUTPUT / "reconciliation_results.csv",
        index=False
    )

    if not sales_match or not profit_match:
        raise ValueError("Financial reconciliation failed.")

    return result


# 6. WRITE BUSINESS FINDINGS
def write_findings(monthly, category, regional, kpis):

    best_category = category.loc[
        category["margin_pct"].idxmax()
    ]

    lowest_category = category.loc[
        category["margin_pct"].idxmin()
    ]

    best_month = monthly.loc[
        monthly["net_sales"].idxmax()
    ]

    best_region = regional.loc[
        regional["net_sales"].idxmax()
    ]

    findings = [
        f"Total net sales: {kpis['Net sales']:,.2f}",
        f"Total cost: {kpis['Total cost']:,.2f}",
        f"Gross profit: {kpis['Gross profit']:,.2f}",
        f"Gross margin: {kpis['Gross margin']:.2%}",
        f"Return rate: {kpis['Return rate']:.2%}",
        f"Highest-margin category: {best_category['category']} "
        f"({best_category['margin_pct']:.2%})",
        f"Lowest-margin category: {lowest_category['category']} "
        f"({lowest_category['margin_pct']:.2%})",
        f"Highest-sales month: {best_month['month']} "
        f"({best_month['net_sales']:,.2f})",
        f"Highest-sales region: {best_region['region']} "
        f"({best_region['net_sales']:,.2f})"
    ]

    (OUTPUT / "findings.txt").write_text(
        "\n".join(findings),
        encoding="utf-8"
    )


# 7. MAIN PROGRAM
def main():

    df, source = load_data()

    kpis, overall, monthly, regional, category = analyse(df)

    workbook = write_workbook(
        kpis, overall, monthly, regional, category
    )

    validation = run_validation(df, kpis)

    reconciliation = check_reconciliation(kpis, overall)

    write_findings(monthly, category, regional, kpis)

    print("\n========== PROJECT COMPLETED ==========")
    print("Input:", source)
    print("Rows analysed:", len(df))

    for key, value in kpis.items():

        if isinstance(value, float):
            print(f"{key}: {value:,.2f}")
        else:
            print(f"{key}: {value}")

    print("\nVALIDATION RESULTS")

    for result in validation:
        print(result["test_id"], result["pass_fail"])

    print("\nRECONCILIATION")
    print(reconciliation)

    print("\nOUTPUT FILES")
    print(workbook)
    print(OUTPUT / "validation_results.csv")
    print(OUTPUT / "reconciliation_results.csv")
    print(OUTPUT / "findings.txt")


if __name__ == "__main__":
    main()
