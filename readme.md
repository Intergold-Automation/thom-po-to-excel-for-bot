# Thom PO PDF to Excel

A web application built with **Streamlit** that automatically extracts order details from Purchase Order (PO) PDFs, matches product suffixes against a lookup spreadsheet, applies business rules, and generates ready-to-use Excel files bundled inside a single ZIP archive.

**Live App:** [https://thom-po-to-excel-for-bot.streamlit.app/](https://thom-po-to-excel-for-bot.streamlit.app/)

---

## Overall Purpose

Processing purchase orders manually takes hours of repetitive copy-pasting—reading multi-page PDF tables, searching for style numbers and sizes in a separate Excel sheet, calculating delivery dates, and formatting individual order sheets.

This tool automates the entire workflow in a few clicks:

* Reads one or multiple PO PDF files at the same time.


* Extracts every order line item and supplier remark automatically.


* Looks up the matching **Style No** and **Design Size** using the item's **Suffix**.


* Applies order classification, customer code, and delivery date rules automatically.


* Produces both a **Combined Master Excel** file and **Individual Formatted PO Excel** files ready for download.



---

## Flow of Information

```text
+-----------------------------------+       +-----------------------------------+
|         1. PO PDF Files           |       |   2. Suffix Style Lookup Excel    |
|  (Single or Multiple .pdf files)  |       |        (.xlsx or .xlsm file)        |
+-----------------+-----------------+       +-----------------+-----------------+
                  |                                           |
                  v                                           v
   [ Extract PO Number, Table Rows, ]        [ Build Dictionary Keyed by Suffix ]
   [    and Supplier Remarks        ]        [   -> Style No & Design Size       ]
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
                    +-------------------+-------------------+
                    |                                       |
                    v                                       v
+---------------------------------------+   +---------------------------------------+
|       4A. Combined_Orders.xlsx        |   |       4B. Individual <PO>.xlsx        |
|  All extracted rows across every PDF  |   |  Styled using template COM-10310.xlsx |
+-------------------+-------------------+   +-------------------+-------------------+
                    |                                       |
                    +-------------------+-------------------+
                                        |
                                        v
                   +-----------------------------------------+
                   |   5. Output ZIP (PO_Output_<time>.zip)  |
                   |  Summary metrics, warnings & download   |
                   +-----------------------------------------+

```

### Step-by-Step Breakdown

1. **File Upload (`app.py`)**: The user uploads one or more PO PDFs and one Suffix Style Lookup Excel file (`.xlsx` or `.xlsm`). The app also checks that the formatting template (`COM-10310.xlsx`) exists in the project folder.


2. **PDF Parsing (`report_generator.py`)**:
* **PO Number**: Extracted from the PDF file name (any sequence of 6+ digits) or from the PDF's first-page header (`Orders n°` / `Commande n°`).


* **Line Items**: Every page is scanned for order tables, capturing rows that begin with a numeric line number (e.g., `10`, `20`, `30`) across 12 data columns.


* **Supplier Remark**: Extracted from the last page under `"Supplier's remark"` or `"Remarques fournisseur"`.




3. **Suffix Lookup & Business Rules**:
* Each line item's `Cust. ref` value is treated as its **Suffix** and matched against the uploaded lookup sheet.


* **Order Type**, **Customer Code**, **Production Delivery Date**, and **Expected Delivery Date** are calculated automatically.




4. **Excel Generation**:
* **`Combined_Orders.xlsx`**: Compiles all raw extracted line items from every uploaded PDF into one master table.


* **`<PO_Number>.xlsx`**: Creates a separate Excel file for each PO by copying cell styles from row 2 of `COM-10310.xlsx` and populating the standardized columns.




5. **Summary & ZIP Download**: All generated spreadsheets are compressed into `PO_Output_YYYYMMDD_HHMMSS.zip`, while the dashboard displays processing metrics, a summary table, and warnings for any unmatched suffixes.



---

## Project Structure

| File | Role |
| --- | --- |
| `app.py` | The Streamlit web interface that handles file uploads, displays metrics/warnings, and provides the ZIP download button.|
| `report_generator.py` | The core backend engine responsible for PDF parsing, Excel lookup matching, business rule logic, styling, and ZIP creation.|
| `COM-10310.xlsx` | The base Excel template whose column structure and cell formatting are cloned for every individual PO output file.|
| `requirements.txt` | Lists the Python libraries needed to run the app (`streamlit`, `pdfplumber`, `openpyxl`, `pandas`).|

---

## How to Use the App

1. Open the app at [https://thom-po-to-excel-for-bot.streamlit.app/](https://thom-po-to-excel-for-bot.streamlit.app/).
2. **Upload PO PDFs**: Click **Browse files** under *1. Upload PO PDF Files* and select one or more PO PDFs.


3. **Upload Lookup File**: Click **Browse files** under *2. Upload Suffix Style Lookup Excel* and select your `.xlsx` or `.xlsm` reference file.


4. **Generate**: Click the **Generate Output ZIP** button.


5. **Review & Download**:
* Check the summary metrics and table to verify how many rows were extracted per PO.


* Review any yellow warning messages if certain suffixes were not found in your lookup file.


* Click **Download Output ZIP** to save your files.





---

## Input File Requirements

### 1. Suffix Style Lookup Excel (`.xlsx` / `.xlsm`)

* The active (first) sheet must contain a header row with these exact column names (case-insensitive):
* `Suffix`
* `Style No`
* `Dsg Size`




* If duplicate suffixes exist in the lookup sheet, the app automatically uses the first matching entry.


* If a suffix from a PDF is not found in the lookup sheet, the app still generates the file, leaves **Design Cd** and **Size** blank, and lists the missing suffix in the warnings panel.



### 2. PO PDF Files (`.pdf`)

* Must contain standard structured tables where valid order rows start with a numeric line number (`10`, `20`, etc.) and include at least 12 columns (`L`, `Ref. frn`, `Cust. ref`, `Ean code`, `Supplier label`, `Qty ordered`, `Price per unit`, `Currency`, `Version art.`, `Total weight x qty`, `Total metal weight 1 x qty`, `Metal type 1`).



---

## Automated Business Rules Reference

| Output Field | Rule Applied |
| --- | --- |
| **Order Type** | Set to **`XSP`** if `Style No` starts with `L-`; otherwise set to **`SPO`**.|
| **Cust Cd** (when remark contains `THOFR`) | **`910310`** if `Style No` starts with `L-`; otherwise **`10310`**.|
| **Cust Cd** (when remark contains `RETOVDE`) | **`910321`** if `Style No` starts with `L-`; otherwise **`10321`**.| **Prd Del Date** | Processing date + **14 days** (`DD/MM/YY`).|
| **Exp Del Date** | Processing date + **16 days** (`DD/MM/YY`).|

---

## Running Locally (For Developers)

To run this application on your own computer:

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