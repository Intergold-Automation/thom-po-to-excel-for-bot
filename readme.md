
# Thom PO PDF to Excel

A web application built with **Streamlit** that automatically extracts order details from Purchase Order (PO) PDFs, matches product suffixes against a lookup spreadsheet, applies business rules, and outputs three consolidated Excel files bundled inside a single ZIP archive.

**Live App:** [https://thom-po-to-excel-for-bot.streamlit.app/](https://thom-po-to-excel-for-bot.streamlit.app/)

---

## Overall Purpose

Processing purchase orders manually takes hours of repetitive copy-pasting—reading multi-page PDF tables, searching for style numbers and sizes in a separate Excel sheet, calculating delivery dates, and separating Lab-Grown Diamond (LGD) orders from Mined orders.

This tool automates the entire workflow in a few clicks:

* Reads one or multiple PO PDF files at the same time.
* Extracts every order line item and supplier remark automatically, including PDFs that omit optional columns like `Version art.`.
* Looks up the matching **Style No** and **Design Size** using the item's **Suffix**.
* Applies order classification, customer code, and delivery date rules automatically.
* Bundles **3 consolidated Excel files** into a single ZIP download:
  1. **`Combined_Orders.xlsx`** — Raw combined table of all extracted rows across every uploaded PDF as-is.
  2. **`lgd.xlsx`** — Formatted template file containing all combined rows where the design number (`Design Cd`) starts with `L-`.
  3. **`mined.xlsx`** — Formatted template file containing all remaining combined rows (where `Design Cd` does not start with `L-`).

---

## Flow of Information

```text
+-----------------------------------+       +-----------------------------------+
|         1. PO PDF Files           |       |   2. Suffix Style Lookup Excel    |
|  (Single or Multiple .pdf files)  |       |        (.xlsx or .xlsm file)        |
+-----------------+-----------------+       +-----------------+-----------------+
                  |                                           |
                  v                                           v
   [ Extract PO Number, Dynamic     ]        [ Build Dictionary Keyed by Suffix ]
   [ Table Header Map, Rows &       ]        [   -> Style No & Design Size       ]
   [ Supplier Remarks               ]        +-----------------+-----------------+
                  |                                           |
                  +---------------------+---------------------+
                                        |
                                        v
                   +-----------------------------------------+
                   |      3. Data Matching & Rule Engine     |
                   |  - Match Suffix to Style No & Size      |
                   |  - Assign Order Type (SPO / XSP)        |
                   |  - Assign Customer Code (Cust Cd)       |
                   |  - Calculate Delivery Dates (+14/+16d)  |
                   +--------------------+--------------------+
                                        |
            +---------------------------+---------------------------+
            |                           |                           |
            v                           v                           v
+-----------------------+   +-----------------------+   +-----------------------+
| 4A. Combined_Orders   |   |      4B. lgd.xlsx     |   |     4C. mined.xlsx    |
| All raw rows as-is    |   | Formatted rows where  |   | Formatted rows for    |
| across every PDF      |   | Design Cd starts "L-" |   | all other Design Cds  |
+-----------+-----------+   +-----------+-----------+   +-----------+-----------+
            |                           |                           |
            +---------------------------+---------------------------+
                                        |
                                        v
                   +-----------------------------------------+
                   |   5. Output ZIP (PO_Output_<time>.zip)  |
                   |  Summary metrics, warnings & download   |
                   +-----------------------------------------+

```

### Step-by-Step Breakdown

1. **File Upload (`app.py`)**: The user uploads one or more PO PDFs and one Suffix Style Lookup Excel file (`.xlsx` or `.xlsm`). The app verifies that the formatting template (`COM-10310.xlsx`) exists in the project folder.
2. **PDF Parsing (`report_generator.py`)**:
* **PO Number**: Extracted from the PDF file name (any sequence of 6+ digits) or from the PDF's first-page header (`Orders n°` / `Commande n°`).
* **Dynamic Table Header Mapping**: Scans every page's tables via `pdfplumber` for the header row containing `Ref. frn` and `Cust. ref`, maps column indices dynamically, and reuses that map across continuation pages. Optional columns (such as `Version art.`) are handled gracefully and left blank if absent.
* **Line Items**: Captures every row whose mapped `L` column contains a numeric line number (e.g., `10`, `20`, `30`).
* **Supplier Remark**: Extracted from the last page under `"Supplier's remark"` or `"Remarques fournisseur"`.


3. **Suffix Lookup & Business Rules**:
* Each line item's `Cust. ref` value is treated as its **Suffix** and matched against the uploaded lookup sheet.
* **Order Type**, **Customer Code**, **Production Delivery Date**, and **Expected Delivery Date** are calculated automatically per PO.


4. **Excel Generation (3 Output Files)**:
* **`Combined_Orders.xlsx`**: Compiles all raw extracted line items from every uploaded PDF into one master table using a standardized 13-column schema (`PO Number` + the 12 order columns).
* **`lgd.xlsx`**: Combines all formatted rows across all PDFs whose `Design Cd` starts with `L-` and formats them using row 2 styles from `COM-10310.xlsx`.
* **`mined.xlsx`**: Combines all remaining formatted rows across all PDFs (where `Design Cd` does not start with `L-`) using row 2 styles from `COM-10310.xlsx`.


5. **Summary & ZIP Download**: All 3 Excel files are compressed into `PO_Output_YYYYMMDD_HHMMSS.zip`, while the dashboard displays processing metrics, a per-PO summary table, and warnings for any unmatched suffixes.

---

## Project Structure

| File | Role |
| --- | --- |
| `app.py` | The Streamlit web interface that handles file uploads, displays metrics/warnings, and provides the ZIP download button. |
| `report_generator.py` | The core backend engine responsible for dynamic PDF table parsing, Excel lookup matching, business rule logic, LGD/Mined splitting, styling, and ZIP creation. |
| `COM-10310.xlsx` | The base Excel template whose column structure and cell formatting are cloned for `lgd.xlsx` and `mined.xlsx`. |
| `requirements.txt` | Lists the Python libraries needed to run the app (`streamlit`, `pdfplumber`, `openpyxl`, `pandas`). |

---

## How to Use the App

1. Open the app at [https://thom-po-to-excel-for-bot.streamlit.app/](https://www.google.com/url?sa=E&source=gmail&q=https://thom-po-to-excel-for-bot.streamlit.app/).
2. **Upload PO PDFs**: Click **Browse files** under *1. Upload PO PDF Files* and select one or more PO PDFs.
3. **Upload Lookup File**: Click **Browse files** under *2. Upload Suffix Style Lookup Excel* and select your `.xlsx` or `.xlsm` reference file.
4. **Generate**: Click the **Generate Output ZIP** button.
5. **Review & Download**:
* Check the summary metrics and table to verify extracted, LGD, and Mined row counts per PO.
* Review any yellow warning messages if certain suffixes were not found in your lookup file.
* Click **Download Output ZIP** to download `PO_Output_<timestamp>.zip` containing `Combined_Orders.xlsx`, `lgd.xlsx`, and `mined.xlsx`.



---

## Input File Requirements

### 1. Suffix Style Lookup Excel (`.xlsx` / `.xlsm`)

* The active (first) sheet must contain a header row with these exact column names (case-insensitive):
* `Suffix`
* `Style No`
* `Dsg Size`


* If duplicate suffixes exist in the lookup sheet, the app automatically uses the first matching entry.
* If a suffix from a PDF is not found in the lookup sheet, the app leaves **Design Cd** and **Size** blank, routes the row into `mined.xlsx`, and lists the missing suffix in the warnings panel.

### 2. PO PDF Files (`.pdf`)

* Must contain structured tables with a header row containing at least `Ref. frn` and `Cust. ref`, where valid order rows start with a numeric line number (`10`, `20`, etc.) in the `L` column.
* Standard supported columns: `L`, `Ref. frn`, `Cust. ref`, `Ean code`, `Supplier label`, `Qty ordered`, `Price per unit`, `Currency`, `Version art.` *(optional)*, `Total weight x qty`, `Total metal weight 1 x qty`, and `Metal type 1`. Any missing optional column defaults to blank in `Combined_Orders.xlsx`.

---

## Automated Business Rules & Routing Reference

| Output Field / File | Rule Applied |
| --- | --- |
| **Output File Routing** | Rows where `Design Cd` (`Style No`) starts with **`L-`** go to **`lgd.xlsx`**; all other rows go to **`mined.xlsx`**. |
| **Order Type** | Set to **`XSP`** if `Style No` starts with `L-`; otherwise set to **`SPO`**. |
| **Cust Cd** (when remark contains `THOFR` or `RETHOBE`) | **`910310`** if `Style No` starts with `L-`; otherwise **`10310`**. |
| **Cust Cd** (when remark contains `RETOVDE`) | **`910321`** if `Style No` starts with `L-`; otherwise **`10321`**. |
| **Prd Del Date** | Processing date + **14 days** (`DD/MM/YY`). |
| **Exp Del Date** | Processing date + **16 days** (`DD/MM/YY`). |

---

## Running Locally (For Developers)

1. **Clone the repository**
```bash
git clone <your-github-repo-url>
cd <your-repo-folder>

```


2. **Install dependencies**
```bash
pip install -r requirements.txt

```


3. **Verify template file**
Make sure `COM-10310.xlsx` is present in the root directory alongside `app.py`.
4. **Start the Streamlit server**
```bash
streamlit run app.py

```



