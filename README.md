
ECOMMERCE PRODUCT AUTOMATION
============================

1. PROJECT OVERVIEW
This project automates updating an e-commerce product catalogue
using data from a farmer extract Excel file.

2. INPUT FILES
- Farmer Extract XL.xlsx
- Product Details XL.xlsx

3. OUTPUT FILES
- Updated Product Details.xlsx
- Matching Report.xlsx

4. AUTOMATION FEATURES
- Intelligent product matching using RapidFuzz.
- Product name similarity scoring.
- Pack size and unit compatibility validation.
- Sale price and MRP updates.
- Stock quantity update using delivered quantity.
- Manual review for ambiguous or incompatible matches.
- Separate reporting of additional/unmatched products.
- Preservation of unrelated catalogue fields.

5. MATCHING RESULTS
- Farmer records: 9
- Successfully updated: 3
- Manual review: 2
- Additional/unmatched: 4

6. HOW TO RUN

Activate the virtual environment:

source venv/bin/activate

Install dependencies if required:

pip install pandas openpyxl xlrd rapidfuzz

Run the automation:

python3 product_updater.py

7. SAFETY
Products with incompatible pack sizes or units are not
automatically updated. Unmatched products are kept separate
for manual review.

8. TECHNOLOGIES
- Python
- Pandas
- OpenPyXL
- RapidFuzz

ECOMMERCE PRODUCT AUTOMATION
============================

1. PROJECT OVERVIEW
This project automates updating an e-commerce product catalogue
using data from a farmer extract Excel file.

2. INPUT FILES
- Farmer Extract XL.xlsx
- Product Details XL.xlsx

3. OUTPUT FILES
- Updated Product Details.xlsx
- Matching Report.xlsx

4. AUTOMATION FEATURES
- Intelligent product matching using RapidFuzz.
- Product name similarity scoring.
- Pack size and unit compatibility validation.
- Sale price and MRP updates.
- Stock quantity update using delivered quantity.
- Manual review for ambiguous or incompatible matches.
- Separate reporting of additional/unmatched products.
- Preservation of unrelated catalogue fields.

5. MATCHING RESULTS
- Farmer records: 9
- Successfully updated: 3
- Manual review: 2
- Additional/unmatched: 4

6. HOW TO RUN

Activate the virtual environment:

source venv/bin/activate

Install dependencies if required:

pip install pandas openpyxl xlrd rapidfuzz

Run the automation:

python3 product_updater.py

7. SAFETY
Products with incompatible pack sizes or units are not
automatically updated. Unmatched products are kept separate
for manual review.

8. TECHNOLOGIES
- Python
- Pandas
- OpenPyXL
- RapidFuzz
