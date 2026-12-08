
import re
import pandas as pd
from rapidfuzz import fuzz
from openpyxl import load_workbook

FARMER_FILE = "Farmer Extract XL.xlsx"
PRODUCT_FILE = "Product Details XL.xlsx"
OUTPUT_FILE = "Updated Product Details.xlsx"
REPORT_FILE = "Matching Report.xlsx"

MATCH_THRESHOLD = 88
AMBIGUITY_GAP = 3.5

UNIT_MAP = {
    "kg": ("weight", 1000),
    "kgs": ("weight", 1000),
    "gm": ("weight", 1),
    "g": ("weight", 1),
    "gram": ("weight", 1),
    "grams": ("weight", 1),
    "piece": ("count", 1),
    "pieces": ("count", 1),
    "pc": ("count", 1),
    "pcs": ("count", 1),
    "bundle": ("bundle", 1),
    "bundles": ("bundle", 1),
    "ml": ("volume", 1),
    "ltr": ("volume", 1000),
    "l": ("volume", 1000),
}


def normalize(value):
    if pd.isna(value):
        return ""
    value = str(value).lower().strip()
    value = re.sub(r"[,()/\-]+", " ", value)
    value = re.sub(r"[^a-z0-9 ]+", " ", value)
    return " ".join(value.split())


def number(value):
    return pd.to_numeric(
        pd.Series([value]), errors="coerce"
    ).iloc[0]


def convert_quantity(quantity, unit):
    q = number(quantity)
    u = str(unit).strip().lower()

    if pd.isna(q) or u not in UNIT_MAP:
        return None, None

    dimension, factor = UNIT_MAP[u]
    return dimension, float(q) * factor


def compatible_pack(farmer, product):
    f_dim, f_qty = convert_quantity(
        farmer["Pack Size"], farmer["Unit"]
    )
    p_dim, p_qty = convert_quantity(
        product["quantity"], product["unit"]
    )

    if f_dim is None or p_dim is None:
        return False

    if f_dim != p_dim:
        return False

    tolerance = max(0.01, abs(p_qty) * 0.02)
    return abs(f_qty - p_qty) <= tolerance


def main():
    farmer = pd.read_excel(FARMER_FILE)
    products = pd.read_excel(PRODUCT_FILE)

    required_farmer = [
        "Product name", "Delivered Qnty", "Unit",
        "Pack Size", "Sale Price", "MRP"
    ]

    required_products = [
        "parent_product_name", "child_product_name",
        "price", "mrp_price", "stock", "quantity", "unit"
    ]

    for col in required_farmer:
        if col not in farmer.columns:
            raise ValueError(f"Missing farmer column: {col}")

    for col in required_products:
        if col not in products.columns:
            raise ValueError(f"Missing catalogue column: {col}")

    updated = products.copy()

    # Identify unique parent products.
    parents = {}

    for idx, row in updated.iterrows():
        parent = normalize(row["parent_product_name"])
        if parent:
            parents.setdefault(parent, row["parent_product_name"])

    matched = []
    manual = []
    additional = []
    updates = {}
    used_rows = set()

    for _, f in farmer.iterrows():

        farmer_name = normalize(f["Product name"])

        if not farmer_name:
            manual.append({
                "Farmer Product": f["Product name"],
                "Reason": "Missing product name"
            })
            continue

        # Compare against unique parent names, not pack labels.
        scores = []

        for normalized_parent, original_parent in parents.items():
            score = fuzz.WRatio(farmer_name, normalized_parent)
            scores.append((score, normalized_parent, original_parent))

        scores.sort(reverse=True)

        best_score, best_key, best_parent = scores[0]

        second_score = max(
            (s[0] for s in scores[1:]),
            default=0
        )

        if best_score < MATCH_THRESHOLD:
            additional.append({
                "Farmer Product": f["Product name"],
                "Best Candidate": best_parent,
                "Score": round(best_score, 1),
                "Reason": "No confident product match"
            })
            continue

        if (
            second_score >= MATCH_THRESHOLD
            and best_score - second_score < AMBIGUITY_GAP
        ):
            manual.append({
                "Farmer Product": f["Product name"],
                "Catalogue Candidate": best_parent,
                "Score": round(best_score, 1),
                "Reason": "Ambiguous product-name match"
            })
            continue

        # Find variants belonging to the selected parent.
        group = updated[
            updated["parent_product_name"].fillna("").map(
                normalize
            ) == best_key
        ]

        options = []

        for idx, product in group.iterrows():
            if compatible_pack(f, product):
                options.append((idx, product))

        if len(options) == 0:
            manual.append({
                "Farmer Product": f["Product name"],
                "Catalogue Candidate": best_parent,
                "Score": round(best_score, 1),
                "Farmer Pack": (
                    f'{f["Pack Size"]} {f["Unit"]}'
                ),
                "Catalogue Packs": "; ".join(
                    f'{r["quantity"]} {r["unit"]}'
                    for _, r in group.iterrows()
                ),
                "Reason": "No compatible pack size or unit"
            })
            continue

        if len(options) > 1:
            manual.append({
                "Farmer Product": f["Product name"],
                "Catalogue Candidate": best_parent,
                "Reason": "Multiple compatible variants"
            })
            continue

        idx, product = options[0]

        if idx in used_rows:
            manual.append({
                "Farmer Product": f["Product name"],
                "Catalogue Candidate": best_parent,
                "Reason": "Catalogue row already used by another delivery"
            })
            continue

        sale = number(f["Sale Price"])
        mrp = number(f["MRP"])
        delivered = number(f["Delivered Qnty"])
        old_stock = number(updated.at[idx, "stock"])

        if any(pd.isna(x) for x in [
            sale, mrp, delivered, old_stock
        ]):
            manual.append({
                "Farmer Product": f["Product name"],
                "Catalogue Candidate": best_parent,
                "Reason": "Missing or invalid price, quantity or stock"
            })
            continue

        old_sale = updated.at[idx, "price"]
        old_mrp = updated.at[idx, "mrp_price"]
        new_stock = float(old_stock) + float(delivered)

        updates[idx] = {
            "price": float(sale),
            "mrp_price": float(mrp),
            "stock": new_stock
        }

        used_rows.add(idx)

        matched.append({
            "Farmer Product": f["Product name"],
            "Catalogue Product": best_parent,
            "Catalogue Variant": product["child_product_name"],
            "Match Score": round(best_score, 1),
            "Old Sale Price": old_sale,
            "New Sale Price": float(sale),
            "Old MRP": old_mrp,
            "New MRP": float(mrp),
            "Old Stock": float(old_stock),
            "Delivered Quantity": float(delivered),
            "Updated Stock": new_stock,
            "Status": "Updated"
        })

    # Change only the three required cells in the original workbook.
    workbook = load_workbook(PRODUCT_FILE)
    sheet = workbook[workbook.sheetnames[0]]

    headers = {
        sheet.cell(1, col).value: col
        for col in range(1, sheet.max_column + 1)
    }

    for idx, values in updates.items():
        excel_row = idx + 2

        for column, value in values.items():
            sheet.cell(
                excel_row, headers[column]
            ).value = value

    workbook.save(OUTPUT_FILE)

    # Create an audit report.
    summary = pd.DataFrame([
        {"Metric": "Farmer records", "Count": len(farmer)},
        {"Metric": "Updated successfully", "Count": len(matched)},
        {"Metric": "Manual review", "Count": len(manual)},
        {"Metric": "Additional/unmatched", "Count": len(additional)}
    ])

    with pd.ExcelWriter(REPORT_FILE, engine="openpyxl") as writer:
        summary.to_excel(
            writer, sheet_name="Summary", index=False
        )
        pd.DataFrame(matched).to_excel(
            writer, sheet_name="Matched", index=False
        )
        pd.DataFrame(manual).to_excel(
            writer, sheet_name="Manual Review", index=False
        )
        pd.DataFrame(additional).to_excel(
            writer, sheet_name="Additional Products", index=False
        )

    print("\n========== PROCESS COMPLETED ==========")
    print("Successfully updated:", len(matched))
    print("Manual review:", len(manual))
    print("Additional/unmatched:", len(additional))
    print("\nGenerated:")
    print(OUTPUT_FILE)
    print(REPORT_FILE)


if __name__ == "__main__":
    main()
