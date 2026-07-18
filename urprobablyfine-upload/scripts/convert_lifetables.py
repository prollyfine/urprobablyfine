"""
convert_lifetables.py — turns the ONS National Life Tables spreadsheet
into lifetables-gb.json for urprobablyfine.com.

WHAT THIS DOES (in plain English)
---------------------------------
The ONS publishes a spreadsheet every year with one worksheet per
three-year period (e.g. "2022-2024"). Each worksheet has two tables
side by side: males on the left, females on the right. For every age
from 0 to 100 it gives, among other things:

  qx = the chance of dying within the next year at that age
       (e.g. 0.004602 at age 0 means 0.46%)
  ex = how many more years someone that age lives on average
       ("period life expectancy")

This script reads the NEWEST worksheet in the file, pulls out qx and ex
for both sexes, builds a "combined" (sex not specified) version, and
writes everything to lifetables-gb.json.

HOW TO DO THE ANNUAL REFRESH (~5 minutes)
-----------------------------------------
1. Download the newest "National life tables: UK" spreadsheet from the
   ONS website (search "ONS national life tables UK"). It will be a
   .xlsx file with a name like nltuk198020234.xlsx.
2. Put it in the same folder as this script.
3. Edit the three lines just below (INPUT_FILE, PUBLISHED, RETRIEVED).
4. Run:  python3 convert_lifetables.py
5. If it prints "OK — wrote lifetables-gb.json", commit the new JSON.
   If it stops with an error, the ONS changed their layout — read the
   error message; it says what was expected vs what was found.
"""

import json
import os
import re
import sys

import openpyxl  # library that reads Excel files (pip install openpyxl)

# All file paths below are relative to THIS SCRIPT's folder (scripts/),
# so the script works no matter which folder you run it from.
HERE = os.path.dirname(os.path.abspath(__file__))

# ══════════════ EDIT THESE THREE LINES AT EACH ANNUAL REFRESH ══════════════
INPUT_FILE = "nltuk198020223.xlsx"  # the ONS spreadsheet you downloaded
PUBLISHED = "2025-12-10"            # publication date shown on the ONS page
RETRIEVED = "2026-07-18"            # the date YOU downloaded it
# ═══════════════════════════════════════════════════════════════════════════

# The JSON goes into the repo's data/ folder, next to this scripts/ folder.
OUTPUT_FILE = os.path.join(HERE, "..", "data", "lifetables-gb.json")

# The ONS gives no combined-sex table, so we build one by imagining a
# cohort of babies born in the UK ratio of roughly 105 boys per 100 girls,
# and letting each sex follow its own published death rates. This ratio is
# an ASSUMPTION (long-run UK average); the result is insensitive to small
# changes in it.
MALE_BIRTH_RATIO = 105 / 205   # share of newborns who are male  (~51.2%)
FEMALE_BIRTH_RATIO = 100 / 205 # share of newborns who are female (~48.8%)

# What the ONS column headers must look like (males left, gap, females right).
EXPECTED_HEADER = ["age", "mx", "qx", "lx", "dx", "ex",
                   "", "age", "mx", "qx", "lx", "dx", "ex"]


def fail(message):
    """Stop with a readable error instead of a Python crash-dump."""
    sys.exit(f"\nSTOPPING — {message}\n"
             "The ONS may have changed their spreadsheet layout. "
             "Compare the new file against last year's by eye, then adjust "
             "this script (or ask Claude to).")


# ── Step 1: open the spreadsheet and find the newest data worksheet ────────
wb = openpyxl.load_workbook(os.path.join(HERE, INPUT_FILE),
                            read_only=True, data_only=True)

# Data worksheets are named like "2022-2024". Pick the one with the
# latest end year; ignore Contents/Notes/etc.
period_sheets = [s for s in wb.sheetnames if re.fullmatch(r"\d{4}-\d{4}", s)]
if not period_sheets:
    fail("found no worksheets named like '2022-2024'.")
release = max(period_sheets, key=lambda s: int(s[-4:]))
ws = wb[release]
print(f"Reading worksheet: {release}")

# ── Step 2: read the rows and check they look the way we expect ────────────
rows = list(ws.iter_rows(values_only=True))

# Row 6 (index 5) should be the column headers.
header = ["" if c is None else str(c).strip() for c in rows[5][:13]]
if header != EXPECTED_HEADER:
    fail(f"row 6 headers were {header}, expected {EXPECTED_HEADER}.")

male = {"qx": [], "ex": []}
female = {"qx": [], "ex": []}
male_lx, male_dx = [], []      # cohort survivors & deaths, used for 'combined'
female_lx, female_dx = [], []

# Rows 7 onward (index 6) are ages 0, 1, 2, ... 100.
for expected_age, row in enumerate(rows[6:6 + 101]):
    # Columns: A=age B=mx C=qx D=lx E=dx F=ex | H=age I=mx J=qx K=lx L=dx M=ex
    m_age, m_qx, m_lx, m_dx, m_ex = row[0], row[2], row[3], row[4], row[5]
    f_age, f_qx, f_lx, f_dx, f_ex = row[7], row[9], row[10], row[11], row[12]

    if m_age != expected_age or f_age != expected_age:
        fail(f"expected age {expected_age}, found male={m_age} female={f_age}.")
    for value, name in [(m_qx, "male qx"), (m_ex, "male ex"),
                        (f_qx, "female qx"), (f_ex, "female ex")]:
        if not isinstance(value, (int, float)):
            fail(f"{name} at age {expected_age} is not a number: {value!r}")

    male["qx"].append(m_qx);   male["ex"].append(m_ex)
    female["qx"].append(f_qx); female["ex"].append(f_ex)
    male_lx.append(m_lx);      male_dx.append(m_dx)
    female_lx.append(f_lx);    female_dx.append(f_dx)

if len(male["qx"]) != 101:
    fail(f"expected 101 ages (0-100), found {len(male['qx'])}.")

# ── Step 3: build the combined ("rather not say") table ────────────────────
# At each age, pool the surviving men and women from our imagined cohort.
#   combined chance of dying = (male deaths + female deaths) / (all alive)
#   combined life expectancy = (total future years lived) / (all alive)
# Total future years for each sex is survivors × their life expectancy,
# which makes the combined ex exact for this pooled cohort — no further
# approximation beyond the birth-ratio assumption above.
combined = {"qx": [], "ex": []}
for age in range(101):
    alive_m = MALE_BIRTH_RATIO * male_lx[age]
    alive_f = FEMALE_BIRTH_RATIO * female_lx[age]
    deaths_m = MALE_BIRTH_RATIO * male_dx[age]
    deaths_f = FEMALE_BIRTH_RATIO * female_dx[age]

    qx = (deaths_m + deaths_f) / (alive_m + alive_f)
    ex = (alive_m * male["ex"][age] + alive_f * female["ex"][age]) \
         / (alive_m + alive_f)

    # Round to match ONS precision: qx to 6 decimals, ex to 2.
    combined["qx"].append(round(qx, 6))
    combined["ex"].append(round(ex, 2))

# ── Step 4: common-sense checks before writing anything ────────────────────
if not (75 < male["ex"][0] < 90) or not (78 < female["ex"][0] < 93):
    fail(f"life expectancy at birth looks wrong: "
         f"male {male['ex'][0]}, female {female['ex'][0]}.")
if not (male["ex"][0] < combined["ex"][0] < female["ex"][0]):
    fail("combined life expectancy at birth should sit between male and female.")

# ── Step 5: write the JSON file the website reads ──────────────────────────
output = {
    "meta": {
        "country": "GB",
        "source": "ONS National Life Tables, United Kingdom",
        "release": release,
        "published": PUBLISHED,
        "retrieved": RETRIEVED,
        "url": ("https://www.ons.gov.uk/peoplepopulationandcommunity/"
                "birthsdeathsandmarriages/lifeexpectancies/datasets/"
                "nationallifetablesunitedkingdomreferencetables"),
        "licence": "Open Government Licence v3.0",
        "notes": (
            "qx = probability of dying within one year at each age; "
            "ex = period life expectancy (average further years to live). "
            "Arrays are indexed by age in whole years, 0 through 100, so "
            "data.female.ex[38] is life expectancy for a 38-year-old woman. "
            "ASSUMPTION: 'combined' is derived, not published by the ONS — "
            "a pooled cohort using a 105:100 male:female birth ratio, each "
            "sex following its own published mortality."
        ),
    },
    "male": male,
    "female": female,
    "combined": combined,
}

os.makedirs(os.path.dirname(OUTPUT_FILE), exist_ok=True)
with open(OUTPUT_FILE, "w") as f:
    json.dump(output, f, indent=1)

print(f"OK — wrote {os.path.normpath(OUTPUT_FILE)}")
print(f"  Life expectancy at birth: male {male['ex'][0]}, "
      f"female {female['ex'][0]}, combined {combined['ex'][0]}")
print(f"  At age 65: male {male['ex'][65]}, female {female['ex'][65]}, "
      f"combined {combined['ex'][65]}")
