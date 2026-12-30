"""Clean GASTAT labour market tables (Saudi nationals only) for analysis and Power BI.

Reads the two official Excel files (never modifies them), checks the results,
and writes labor_market_clean.xlsx. Run: python prepare_data.py
"""
import re
import sys
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

HERE = Path(__file__).resolve().parent
Q1_FILE = HERE / "gastat_q1_2026..xlsx"  # the double dot is in the original file name
Q2_FILE = HERE / "gastat_q2_2026.xlsx"
OUTPUT = HERE / "labor_market_clean.xlsx"

SAUDI = "السعوديين"
GENDERS = {"الذكور": "Men", "الاناث": "Women", "الإجمالي": "Total"}
QUARTERS = {"الأول": 1, "الاول": 1, "الثاني": 2, "الثالث": 3, "الرابع": 4}
REGIONS = {
    "الرياض": "Riyadh",
    "مكة المكرمة": "Makkah",
    "المدينة المنورة": "Madinah",
    "القصيم": "Qassim",
    "المنطقة الشرقية": "Eastern Province",
    "عسير": "Asir",
    "تبوك": "Tabuk",
    "حائل": "Hail",
    "الحدود الشماليه": "Northern Borders",
    "جازان": "Jazan",
    "نجران": "Najran",
    "الباحة": "Al Bahah",
    "الجوف": "Al Jawf",
}
# 25-54 and 15+ also appear in the table, but they overlap these groups.
AGES = {"15-24": "15-24", "25-34": "25-34", "35-44": "35-44", "45-54": "45-54", "+ 55": "55+"}


def clean(value):
    """Return cell text with extra spaces removed."""
    return " ".join(str(value).split()) if value is not None else ""


def parse_quarter(label):
    """'الربع الثاني 2026' -> '2026 Q2'. Returns None for any other text.

    GASTAT sometimes misspells the first word ("quarter"), so only the second
    word (which quarter) and the year are used.
    """
    match = re.fullmatch(r"\S+ (\S+) (\d{4})", clean(label))
    if match and match[1] in QUARTERS:
        return f"{match[2]} Q{QUARTERS[match[1]]}"
    return None


def read_table(path, sheet, label_col, parse_label):
    """Read the Saudi columns of one GASTAT table into: label, Men, Women, Total.

    Values are not rounded here, so that differences can be calculated exactly.
    """
    ws = openpyxl.load_workbook(path, data_only=True)[sheet]
    # Row 6 holds nationality (merged cells) and row 7 holds gender.
    start = next((c.column for c in ws[6] if clean(c.value) == SAUDI), None)
    if start is None:
        raise ValueError(f"{path.name}, sheet {sheet}: Saudi column header not found")
    columns = {}
    for col in range(start, start + 3):
        columns[col] = GENDERS.get(clean(ws.cell(7, col).value))
    if set(columns.values()) != set(GENDERS.values()):
        raise ValueError(f"{path.name}, sheet {sheet}: unexpected gender headers")

    rows = []
    for row in range(8, ws.max_row + 1):
        label = parse_label(ws.cell(row, label_col).value)
        if label:  # titles, footnotes and annual rows do not match, so they are skipped
            values = {name: ws.cell(row, col).value for col, name in columns.items()}
            rows.append({"label": label, **values})
    df = pd.DataFrame(rows, columns=["label", *GENDERS.values()])
    numbers = list(GENDERS.values())
    df[numbers] = df[numbers].apply(pd.to_numeric, errors="coerce")
    return df


def region_name(value):
    return REGIONS.get(clean(value))


def age_name(value):
    return AGES.get(clean(value))


def gender_gap(quarter):
    """Women's minus men's unemployment rate, from unrounded values."""
    rates = read_table(Q2_FILE, "2-1", 1, parse_quarter).set_index("label").loc[quarter]
    return round(float(rates["Women"] - rates["Men"]), 1)


def build_tables():
    unemployment = read_table(Q2_FILE, "2-1", 1, parse_quarter)
    participation = read_table(Q2_FILE, "5-1", 1, parse_quarter)
    trend = pd.merge(
        unemployment.melt("label", var_name="Gender", value_name="Unemployment Rate"),
        participation.melt("label", var_name="Gender", value_name="Participation Rate"),
        on=["label", "Gender"],
        how="outer",
    ).rename(columns={"label": "Quarter"})
    trend = trend.sort_values(["Quarter", "Gender"], ignore_index=True)

    names = {"Total": "Total Rate", "Men": "Men Rate", "Women": "Women Rate"}
    regions = read_table(Q2_FILE, "2-4", 1, region_name).rename(columns={"label": "Region", **names})
    regions = regions[["Region", *names.values()]]
    previous = read_table(Q1_FILE, "2-4", 1, region_name)[["label", "Total"]]
    previous.columns = ["Region", "Total Rate Q1"]
    regions = regions.merge(previous, on="Region", how="outer")
    # Changes use unrounded rates. Rounding happens once, at the end.
    regions["Change from Q1"] = regions["Total Rate"] - regions["Total Rate Q1"]
    regions = regions.sort_values("Total Rate", ascending=False, ignore_index=True)

    age = read_table(Q2_FILE, "2-2", 2, age_name).rename(
        columns={"label": "Age Group", **names, "Total": "Unemployment Rate"}
    )[["Age Group", "Unemployment Rate", "Men Rate", "Women Rate"]]

    # One row only, so Power BI cards show the value without any aggregation.
    total = trend[trend["Gender"] == "Total"].set_index("Quarter")
    now, year_ago = total.loc["2026 Q2"], total.loc["2025 Q2"]
    summary = pd.DataFrame([{
        "Period": "2026 Q2",
        "Unemployment Rate": now["Unemployment Rate"],
        "Participation Rate": now["Participation Rate"],
        "Change vs 2025 Q2": now["Unemployment Rate"] - year_ago["Unemployment Rate"],
    }])
    tables = {"Trend": trend, "Regions": regions, "Age": age, "Summary": summary}
    return {name: df.round(1) for name, df in tables.items()}


def run_checks(tables):
    """Print every check; stop with an error if any of them fails."""
    trend, regions, age = tables["Trend"], tables["Regions"], tables["Age"]
    expected_quarters = [f"{y} Q{q}" for y in range(2021, 2027) for q in range(1, 5)][:22]
    latest = trend[trend["Quarter"] == "2026 Q2"].set_index("Gender")["Unemployment Rate"]
    region = regions.set_index("Region")["Total Rate"]

    # (description, actual, expected)
    checks = [
        ("22 quarters, 2021 Q1 to 2026 Q2, no gaps", sorted(trend["Quarter"].unique()), expected_quarters),
        ("Trend has 66 rows (22 quarters x 3)", len(trend), 66),
        ("13 regions", sorted(regions["Region"]), sorted(REGIONS.values())),
        ("5 age groups", list(age["Age Group"]), list(AGES.values())),
        ("2026 Q2 total = 6.5", latest.get("Total"), 6.5),
        ("2026 Q2 men = 4.8", latest.get("Men"), 4.8),
        ("2026 Q2 women = 9.6", latest.get("Women"), 9.6),
        ("2026 Q2 gender gap = 4.7 (from unrounded values)", gender_gap("2026 Q2"), 4.7),
        ("Riyadh = 4.2", region.get("Riyadh"), 4.2),
        ("Northern Borders = 10.4", region.get("Northern Borders"), 10.4),
    ]
    for name, df in tables.items():
        checks.append((f"No missing values in {name}", int(df.isna().sum().sum()), 0))

    failed = []
    for description, actual, expected in checks:
        passed = actual == expected
        print(f"[{'PASS' if passed else 'FAIL'}] {description}")
        if not passed:
            failed.append(f"{description}: expected {expected}, got {actual}")
    if failed:
        raise ValueError("Data checks failed:\n  " + "\n  ".join(failed))


def export(tables):
    with pd.ExcelWriter(OUTPUT, engine="openpyxl") as writer:
        for name, df in tables.items():
            df.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]
            table = Table(displayName=name, ref=ws.dimensions)
            table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
            ws.add_table(table)
            for i, column in enumerate(df.columns, start=1):
                ws.column_dimensions[get_column_letter(i)].width = len(column) + 6
                if pd.api.types.is_float_dtype(df[column]):
                    for row in range(2, len(df) + 2):
                        ws.cell(row, i).number_format = "0.0"


if __name__ == "__main__":
    try:
        tables = build_tables()
        run_checks(tables)
    except (ValueError, KeyError, FileNotFoundError) as error:
        sys.exit(f"\nERROR: {error}\nNo file was written.")
    export(tables)
    print(f"\nAll checks passed. Saved {OUTPUT.name}")
