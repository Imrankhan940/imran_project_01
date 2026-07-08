from openpyxl import load_workbook
import math

# =====================================
# FILE PATH
# =====================================

file_path = r"C:\Users\acer\Downloads\payout.xlsx"

# =====================================
# LOAD WORKBOOK
# =====================================

wb = load_workbook(file_path)

used_ws = wb["USED"]
irr_ws = wb["CALCULATION IRR"]
tenure_ws = wb["CALCULATION TENURE"]

# =====================================
# CREATE OUTPUT SHEET
# =====================================

if "IRR_OUTPUT" in wb.sheetnames:
    del wb["IRR_OUTPUT"]

output_ws = wb.copy_worksheet(used_ws)
output_ws.title = "IRR_OUTPUT"

# =====================================
# GET HEADERS
# =====================================

headers = {}

for col in range(1, output_ws.max_column + 1):

    header = output_ws.cell(1, col).value

    if header:
        headers[str(header).strip()] = col

required_cols = [
    "DISB LENDER",
    "LOAN TYPE",
    "TOTAL LOAN AMOUNT",
    "LENDER IRR",
    "LENDER TENURE",
    "TIER",
    "IRR sub",
    "Tenure sub"
]

for col in required_cols:

    if col not in headers:
        raise Exception(f"Column not found : {col}")

# =====================================
# SLAB MATCH
# =====================================

def slab_match(amount, slab):

    slab = str(slab).replace(" ", "")

    try:

        if slab.startswith(">="):
            return amount >= float(slab[2:])

        elif slab.startswith("<="):
            return amount <= float(slab[2:])

        elif slab.startswith("<"):
            return amount < float(slab[1:])

        elif slab.startswith(">"):
            return amount > float(slab[1:])

        elif "-" in slab:

            low, high = slab.split("-")

            return float(low) <= amount < float(high)

    except:
        pass

    return False

# =====================================
# LOAD IRR RULES
# =====================================

irr_rules = []

for row in range(2, irr_ws.max_row + 1):

    lender = irr_ws.cell(row, 2).value
    loan_type = irr_ws.cell(row, 3).value
    amount_slab = irr_ws.cell(row, 4).value
    raac_rate = irr_ws.cell(row, 5).value
    min_rate = irr_ws.cell(row, 6).value
    drop_count = irr_ws.cell(row, 7).value
    subvent_pct = irr_ws.cell(row, 8).value
    tier = irr_ws.cell(row, 9).value

    if lender is None:
        continue

    try:

        irr_rules.append({
            "lender": str(lender).strip().upper(),
            "loan_type": str(loan_type).strip().upper(),
            "slab": str(amount_slab).strip(),
            "raac": float(raac_rate),
            "min": float(min_rate),
            "drop": abs(float(drop_count)) * 100,
            "subvent": abs(float(subvent_pct)) * 100,
            "tier": str(tier).strip().upper()
        })

    except:
        continue

# =====================================
# LOAD TENURE RULES
# =====================================

tenure_rules = []

for row in range(2, tenure_ws.max_row + 1):

    lender = tenure_ws.cell(row, 2).value
    tenure_cond = tenure_ws.cell(row, 3).value
    tenure_sub = tenure_ws.cell(row, 4).value

    if lender is None:
        continue

    tenure_rules.append({
        "lender": str(lender).strip().upper(),
        "condition": str(tenure_cond).strip(),
        "subvention": str(tenure_sub).strip()
    })

print("IRR Rules :", len(irr_rules))
print("Tenure Rules :", len(tenure_rules))

# =====================================
# COLUMN NUMBERS
# =====================================

irr_sub_col = headers["IRR sub"]
tenure_sub_col = headers["Tenure sub"]

updated_count = 0

# =====================================
# MAIN LOOP
# =====================================

for row in range(2, output_ws.max_row + 1):

    try:

        lender = str(
            output_ws.cell(
                row,
                headers["DISB LENDER"]
            ).value
        ).strip().upper()

        loan_type = str(
            output_ws.cell(
                row,
                headers["LOAN TYPE"]
            ).value
        ).strip().upper()

        tier = str(
            output_ws.cell(
                row,
                headers["TIER"]
            ).value
        ).strip().upper()

        loan_amount = float(
            output_ws.cell(
                row,
                headers["TOTAL LOAN AMOUNT"]
            ).value
        )

        lender_irr = float(
            output_ws.cell(
                row,
                headers["LENDER IRR"]
            ).value
        )

        lender_tenure = float(
            output_ws.cell(
                row,
                headers["LENDER TENURE"]
            ).value
        )

    except:
        continue

    # =================================
    # IRR RULE MATCH
    # =================================

    irr_rule = None

    for rule in irr_rules:

        if rule["lender"] != lender:
            continue

        if rule["loan_type"] != loan_type:
            continue

        if rule["tier"] != tier:
            continue

        if slab_match(
            loan_amount,
            rule["slab"]
        ):
            irr_rule = rule
            break

    # =================================
    # IRR CALCULATION
    # =================================
    if irr_rule:

        raac = irr_rule["raac"]
        min_rate = irr_rule["min"]
        drop = irr_rule["drop"]
        subvent = irr_rule["subvent"]

        if lender_irr >= raac:

            irr_result = "0%"

        elif lender_irr < min_rate:

            irr_result = "ZERO PAYOUT"

        else:

            difference = raac - lender_irr

            slabs = math.ceil(
                difference / drop
            )

            irr_sub = slabs * subvent

            irr_result = f"-{irr_sub:.2f}%"

        output_ws.cell(
            row,
            irr_sub_col
        ).value = irr_result

    # =================================
    # TENURE CALCULATION
    # =================================

    tenure_result = "RULE NOT FOUND"

    for rule in tenure_rules:

        if rule["lender"] != lender:
            continue

        condition = rule["condition"]

        if condition.startswith("<="):

            value = float(
                condition.replace("<=", "")
            )

            if lender_tenure <= value:

                tenure_result = rule["subvention"]
                break

        elif condition.startswith("<"):

            value = float(
                condition.replace("<", "")
            )

            if lender_tenure < value:

                tenure_result = rule["subvention"]
                break

        elif condition.startswith(">"):

            value = float(
                condition.replace(">", "")
            )

            if lender_tenure > value:

                tenure_result = rule["subvention"]
                break

    output_ws.cell(
        row,
        tenure_sub_col
    ).value = tenure_result

    updated_count += 1

# =====================================
# SAVE FILE
# =====================================

wb.save(file_path)

print("=" * 50)
print("IRR & TENURE CALCULATION COMPLETED")
print("Rows Updated :", updated_count)
print("Workbook Saved")
print("=" * 50)