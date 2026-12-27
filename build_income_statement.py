"""
build_income_statement.py
=========================

ABOUT THIS CODE
---------------
This script was written by Claude (Anthropic) from a specification I wrote,
then reviewed, corrected and run by me against the real source files.
The design decisions it implements, and their trade-offs, are documented
in the README.


WHAT THIS SCRIPT DOES
---------------------
We have 4 Excel files: the monthly profit and loss report (P&L)
of 2 companies, for 2 years.
This script turns them into ONE simple table called income_statement.csv.

It works in 3 steps. After each step it saves a file, so you can open it
and check that everything looks right before going on:

    Step 1 -> step1_merged.csv       Put the 4 Excel files together
    Step 2 -> step2_scaled.csv       Scale every amount by the factor
                                     stored in scaling_factor.txt
    Step 3 -> income_statement.csv   Translate to English and hide private names

COLUMNS OF THE FINAL TABLE
--------------------------
    company        which company: "h" = HORMIGONES, "s" = Sucesores
    date           the month, shown as its first day (1/1/2024 = January 2024)
    category       the big block of the P&L (for example "Staff costs")
    account_group  the first 3 digits of the account number (for example 640)
    account_code   the full 9-digit account number (for example 640000001)
    account_name   what the account is (for example "wages and salaries")
    amount         the money for that month

FILES YOU NEED NEXT TO THIS SCRIPT
----------------------------------
    - An "input" folder with the 4 Excel files inside.
    - scaling_factor.txt: a single number, the factor every amount is
      multiplied by before publishing. Not included in this repository.
      Copy scaling_factor.example.txt and set your own value.
    - account_mapping.csv: the translation list, filled in by hand.
      Each line says: "this Spanish account becomes this English name
      and this account number".
      To change a translation, edit that file. You don't need to touch
      the Python code.

HOW TO RUN IT
-------------
    pip install pandas openpyxl
    python build_income_statement.py
"""

# ---------------------------------------------------------------------------
# TOOLS WE USE
# ---------------------------------------------------------------------------
# re       -> finds lines that follow a pattern, for example
#             "a line that starts with 9 numbers".
# Decimal  -> does maths with money without small mistakes.
#             (Normal Python numbers can give odd results:
#              0.1 + 0.2 = 0.30000000000000004)
# Path     -> handles folder and file paths on any computer.
# pandas   -> works with tables, like Excel but inside Python.
import re
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import pandas as pd


# ---------------------------------------------------------------------------
# SETTINGS
# ---------------------------------------------------------------------------
# Everything you may want to change is here, at the top.
# You should not need to change anything further down.

# The folder where this script is saved.
# The script expects this layout:
#   my_project/
#     build_income_statement.py   <- this script
#     account_mapping.csv         <- the translation list
#     input/                      <- put the 4 Excel files here
#     output/                     <- the script creates this folder for you
PROJECT_FOLDER = Path(__file__).parent
INPUT_FOLDER = PROJECT_FOLDER / "input"
OUTPUT_FOLDER = PROJECT_FOLDER / "output"
ACCOUNT_MAPPING_FILE = PROJECT_FOLDER / "account_mapping.csv"

# The 4 files, written out one by one.
# We write the company and the year ourselves, so the script never has to
# guess them from the file name.
# The order of this list is the order of the rows in the final table.
INPUT_FILES = [
    # (company, year, file name)
    ("s", 2024, "company_s_pnl_2024.xlsx"),
    ("s", 2025, "company_s_pnl_2025.xlsx"),
    ("h", 2024, "company_h_pnl_2024.xlsx"),
    ("h", 2025, "company_h_pnl_2025.xlsx"),
]

# In the Excel files each month is a column with its Spanish name.
# This list turns each name into the month number.
MONTH_COLUMNS = {
    "Enero": 1, "Febrero": 2, "Marzo": 3, "Abril": 4,
    "Mayo": 5, "Junio": 6, "Julio": 7, "Agosto": 8,
    "Septiembre": 9, "Octubre": 10, "Noviembre": 11, "Diciembre": 12,
}

# Step 2 multiplies every amount by a scaling factor, so the published
# figures keep real proportions without being real euros.
# The factor itself is not part of this repository: it lives in
# scaling_factor.txt, one number on one line (1.00 means no scaling).
# We read it as text and wrap it in Decimal, so Python keeps it exact.
SCALING_FACTOR_FILE = PROJECT_FOLDER / "scaling_factor.txt"


def load_scaling_factor():
    """Read the scaling factor from its own file, outside the code."""
    if not SCALING_FACTOR_FILE.exists():
        raise FileNotFoundError(
            f"Missing {SCALING_FACTOR_FILE.name}. "
            "Copy scaling_factor.example.txt and set your own value."
        )
    text = SCALING_FACTOR_FILE.read_text(encoding="utf-8").strip()
    return Decimal(text)


SCALING_FACTOR = load_scaling_factor()

# Translation of the big P&L blocks, from Spanish to English (used in step 3).
# On the left, the Spanish text as it appears in Excel, without its number
# (step 1 removes the "6. " part at the start).
CATEGORY_TRANSLATION = {
    "Importe neto cifra de negocios": "Net turnover",
    "Variación exist. prod. term. y en curso":
        "Changes in inventories of finished goods and work in progress",
    "Trab.realizados por la emp. para su activ": "Own work capitalized",
    "Aprovisionamientos": "Raw materials and consumables",
    "Otros ingresos de explotación": "Other operating income",
    "Gastos de personal": "Staff costs",
    "Otros gastos de explotación": "Other operating expenses",
    "Amortización del inmovilizado": "Depreciation and amortization",
    "Deterioro y Rtdo. enajenaciones inmovil.":
        "Impairment and gains or losses on disposal of fixed assets",
    "Otros resultados": "Non operating income and expenses",
    "Ingresos financieros": "Finance income",
    "Gastos financieros": "Finance costs",
    "Variación valor razonable instrum. finan":
        "Changes in fair value of financial instruments",
    "Impuestos sobre beneficios": "Corporate income tax",
}


# ---------------------------------------------------------------------------
# HOW WE RECOGNISE EACH TYPE OF LINE IN THE EXCEL
# ---------------------------------------------------------------------------
# The first column of the Excel ("Descripción") mixes 5 types of lines:
#
#   "      6. Gastos de personal"            <- block title   -> we keep it as the category
#   "         640******  Sueldos y salar"    <- block subtotal -> we skip it
#   "         640000001  SUELDOS Y SALAR"    <- real account   -> WE KEEP THIS
#   "         b) Otros ingresos financieros" <- small title    -> we skip it
#   "   A) Resultado explotación ..."        <- big total      -> we skip it
#
# We only keep the real accounts.
# Subtotals and totals are sums of the real accounts,
# so keeping them would count the same money twice.
#
# The two lines below are "patterns" that describe what a line looks like.
# You don't need to learn the symbols; this is what they mean:

# Block title: a number, a dot, then the name.  Example: "6. Gastos de personal"
SECTION_PATTERN = re.compile(r"^\s*(\d+)\.\s+(.+)$")

# Real account: exactly 9 numbers, then the name.  Example: "640000001  SUELDOS..."
# A subtotal like "640******" does not fit, because "*" is not a number.
DETAIL_ACCOUNT_PATTERN = re.compile(r"^\s*(\d{9})\s+(.+)$")


# ===========================================================================
# STEP 1 - PUT THE 4 EXCEL FILES TOGETHER
# ===========================================================================
def read_one_pnl_file(file_path, company, year):
    """
    Read ONE Excel file and return a table with one line per account and month.

    In the Excel the 12 months sit side by side (one column per month).
    We want them one under the other (one line per month),
    because that is much easier to filter, add up and chart.
    """
    # Open the Excel. Its first row has the column titles
    # ("Descripción", "Enero", ..., "Totales").
    sheet = pd.read_excel(file_path, header=0)

    rows = []                 # here we collect the lines we want to keep
    current_category = None   # remembers the last block title we read

    # Read the Excel from top to bottom, one line at a time.
    for _, line in sheet.iterrows():
        description = str(line["Descripción"])

        # --- Is it a block title? (for example "6. Gastos de personal") ---
        section_match = SECTION_PATTERN.match(description)
        if section_match:
            # Keep just the name, without the number in front.
            # Every account below this line belongs to this block.
            current_category = section_match.group(2).strip()
            continue  # go to the next line

        # --- Is it a real account? (for example "640000001 SUELDOS...") ---
        account_match = DETAIL_ACCOUNT_PATTERN.match(description)
        if not account_match:
            # It is a subtotal, a small title or a total: we skip it.
            continue

        account_code = int(account_match.group(1))      # the 9 numbers
        account_name = account_match.group(2).strip()   # the name after them

        # Write one line per month.
        # We leave out the "Totales" column: we can always add up the
        # months again ourselves.
        for month_name, month_number in MONTH_COLUMNS.items():
            rows.append({
                "company": company,
                "year": year,
                "month": month_number,
                "category": current_category,
                # The account group is the first 3 numbers of the account.
                # Dividing by 1,000,000 cuts off the last 6 numbers:
                # 640000001 -> 640
                "account_group": account_code // 1_000_000,
                "account_code": account_code,
                "account_name": account_name,
                "amount": line[month_name],
            })

    return pd.DataFrame(rows)


def step1_merge_files():
    """Read the 4 files and put them one under the other in a single table."""
    tables = []
    for company, year, file_name in INPUT_FILES:
        file_path = INPUT_FOLDER / file_name
        print(f"  reading {company} {year}: {file_name}")
        tables.append(read_one_pnl_file(file_path, company, year))

    # Stack the 4 tables one under the other, like copy-pasting them
    # into one Excel sheet. The lines get new numbers 0, 1, 2...
    merged = pd.concat(tables, ignore_index=True)

    # Put the lines in order: first by file (the order of INPUT_FILES),
    # then by month. Inside each month, the accounts keep the same
    # order as in the Excel, so the table reads like the original report.
    file_order = {(c, y): i for i, (c, y, _) in enumerate(INPUT_FILES)}
    merged["file_order"] = [file_order[(c, y)]
                            for c, y in zip(merged["company"], merged["year"])]
    merged = merged.sort_values(["file_order", "month"], kind="stable")
    merged = merged.drop(columns="file_order").reset_index(drop=True)

    # Build the date column: the first day of each month,
    # written month/day/year (for example 3/1/2024 = March 2024).
    merged["date"] = (merged["month"].astype(str) + "/1/"
                      + merged["year"].astype(str))

    return merged


# ===========================================================================
# STEP 2 - SCALE EVERY AMOUNT
# ===========================================================================
def scale_amount(value):
    """
    Scale one amount and round it to cents.

    Why not just use Python's normal round()?
    Because it sometimes rounds the last cent the "wrong" way for money.
    Example: any amount landing on -528.905
        normal Python round()  -> -528.90   (not what an accountant expects)
        the way we do it here  -> -528.91   (the usual rule: 5 rounds up)
    """
    # Turn the number into exact money, then apply the factor.
    exact_value = Decimal(str(value)) * SCALING_FACTOR
    # Round to 2 decimals, with the usual rule (5 and above rounds up).
    rounded = exact_value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return float(rounded)


def step2_scale(table):
    """Apply the scaling factor to every amount in the table."""
    # Work on a copy, so the step 1 table stays exactly as it was.
    scaled = table.copy()
    # Apply scale_amount to every amount, one by one.
    scaled["amount"] = scaled["amount"].apply(scale_amount)
    return scaled


# ===========================================================================
# STEP 3 - TRANSLATE AND HIDE PRIVATE NAMES
# ===========================================================================
def step3_translate(table):
    """
    1. Translate the block names (categories) to English.
    2. Change each account's name and number using account_mapping.csv.
       That list does 3 things at once:
         - translates names to English
             "SUELDOS Y SALARIOS" -> "wages and salaries"
         - hides private names (banks, vehicles, investment funds)
             "INTERESES LEASING IVECO3" -> "lease interest h1"
         - gives both companies the same number for the same thing
             Sucesores' cement account 601000003 -> 601000002,
             the number HORMIGONES uses for cement
    """
    translated = table.copy()

    # --- 3.1 Translate the categories --------------------------------------
    translated["category"] = translated["category"].map(CATEGORY_TRANSLATION)

    # Check: if a category is not in our translation list, it comes out
    # empty. We would rather stop and say so than save a table with gaps.
    missing = table.loc[translated["category"].isna(), "category"].unique()
    if len(missing) > 0:
        raise ValueError(f"Add these categories to CATEGORY_TRANSLATION: {list(missing)}")

    # --- 3.2 Translate the accounts ----------------------------------------
    mapping = pd.read_csv(ACCOUNT_MAPPING_FILE)

    # This works like VLOOKUP in Excel: for each line of our table, look
    # in the translation list for the same company and the same original
    # account number, and bring back its new number and English name.
    # validate="many_to_one" stops the script if the list has the same
    # account twice (that would duplicate lines without warning).
    translated = translated.merge(
        mapping[["company", "source_code", "target_code", "account_name_en"]],
        how="left",
        left_on=["company", "account_code"],
        right_on=["company", "source_code"],
        validate="many_to_one",
    )

    # Check: is any account missing from the translation list?
    # If so, stop and show which ones need to be added.
    not_mapped = translated[translated["target_code"].isna()]
    if len(not_mapped) > 0:
        accounts = not_mapped[["company", "account_code", "account_name"]].drop_duplicates()
        raise ValueError(f"Add these accounts to {ACCOUNT_MAPPING_FILE}:\n{accounts}")

    # Replace the Spanish number and name with the new ones.
    translated["account_code"] = translated["target_code"].astype(int)
    translated["account_name"] = translated["account_name_en"]
    # The account number may have changed, so work out its group again.
    translated["account_group"] = translated["account_code"] // 1_000_000

    # Keep only the columns we want, in the final order.
    final_columns = ["company", "date", "category", "account_group",
                     "account_code", "account_name", "amount"]
    return translated[final_columns]


# ===========================================================================
# CHECKS - catch mistakes before anyone uses the table
# ===========================================================================
def check_totals_match(step1_table, final_table):
    """
    The total of each company and month must be the same before and after,
    once the scaling factor is applied. If a line got lost or copied twice,
    the totals change.
    We accept a few cents of difference, because each line was rounded
    on its own.
    """
    before = (step1_table.groupby(["company", "date"])["amount"].sum()
              * float(SCALING_FACTOR))
    after = final_table.groupby(["company", "date"])["amount"].sum()
    max_difference = (before - after).abs().max()
    print(f"  biggest difference in monthly totals: {max_difference:.4f} EUR")
    if max_difference >= 1:
        raise ValueError(
            "Totals do not match: some lines were lost or copied twice "
            f"(biggest difference: {max_difference:.4f} EUR)"
        )


def check_no_duplicates(final_table):
    """Each account must appear only once per company and month."""
    duplicated = final_table.duplicated(["company", "date", "account_code"]).sum()
    print(f"  repeated lines: {duplicated}")
    if duplicated > 0:
        raise ValueError(
            f"{duplicated} repeated lines: two Spanish accounts were given "
            "the same new account number"
        )


# ===========================================================================
# RUN EVERYTHING - the 3 steps in order
# ===========================================================================
def main():
    # Create the output folder if it doesn't exist yet.
    OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)

    print("STEP 1/3 - putting the 4 Excel files together")
    merged = step1_merge_files()
    merged.to_csv(OUTPUT_FOLDER / "step1_merged.csv", index=False)
    print(f"  {len(merged)} lines saved in step1_merged.csv")

    print("STEP 2/3 - scaling every amount")
    scaled = step2_scale(merged)
    scaled.to_csv(OUTPUT_FOLDER / "step2_scaled.csv", index=False)
    print(f"  {len(scaled)} lines saved in step2_scaled.csv")

    print("STEP 3/3 - translating and hiding private names")
    final = step3_translate(scaled)

    print("CHECKS")
    check_totals_match(merged, final)
    check_no_duplicates(final)

    final.to_csv(OUTPUT_FOLDER / "income_statement.csv", index=False)
    print(f"DONE - {len(final)} lines saved in income_statement.csv")


# Start the script only when you run this file directly
# (python build_income_statement.py).
if __name__ == "__main__":
    main()
