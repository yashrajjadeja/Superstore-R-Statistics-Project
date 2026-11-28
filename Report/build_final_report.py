"""
Generates Final_Project_Report.docx for:
  Statistical Analysis of Superstore Sales, Profitability and Customer Patterns Using R
Matches the exact format/structure of the reference DOCX uploaded by the user.
"""
import os
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE   = r"C:\Users\Yashrajsinh Jadeja\OneDrive\Desktop\STATISTICS ESSENTIALS FOR AI & DATA SCIENCE USING R"
GRAPHS = os.path.join(BASE, "Graphs")
OUT    = os.path.join(BASE, "Report", "Final_Project_Report.docx")
FONT   = "Calibri"

doc = Document()

# ── Page layout (matches reference: 8.5×11, 1-inch all margins) ───────────────
for section in doc.sections:
    section.page_width    = Inches(8.5)
    section.page_height   = Inches(11)
    section.top_margin    = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin   = Inches(1)
    section.right_margin  = Inches(1)

# ── Modify built-in heading styles to match reference ─────────────────────────
h1 = doc.styles["Heading 1"]
h1.font.name = FONT
h1.font.bold = True
h1.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
h1.paragraph_format.space_before = Pt(12)
h1.paragraph_format.space_after  = Pt(6)

h2 = doc.styles["Heading 2"]
h2.font.name = FONT
h2.font.bold = True
h2.font.color.rgb = RGBColor(0x2E, 0x74, 0xB5)
h2.paragraph_format.space_before = Pt(8)
h2.paragraph_format.space_after  = Pt(4)

normal = doc.styles["Normal"]
normal.font.name = FONT
normal.font.size = Pt(12)

lp = doc.styles["List Paragraph"]
lp.font.name = FONT
lp.font.size = Pt(12)

# ── Helpers ───────────────────────────────────────────────────────────────────
def ctr(text, bold=False, size=14):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.bold = bold; r.font.name = FONT; r.font.size = Pt(size)
    return p

def norm(text, align=WD_ALIGN_PARAGRAPH.JUSTIFY, bold=False, italic=False, size=12):
    p = doc.add_paragraph()
    p.alignment = align
    r = p.add_run(text)
    r.bold = bold; r.italic = italic; r.font.name = FONT; r.font.size = Pt(size)
    return p

def norm_mix(parts, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    """parts = list of (text, bold, italic, size)"""
    p = doc.add_paragraph()
    p.alignment = align
    for text, bold, italic, size in parts:
        r = p.add_run(text)
        r.bold = bold; r.italic = italic; r.font.name = FONT; r.font.size = Pt(size)
    return p

def bullet(parts):
    """List Paragraph bullet, parts = [(text, bold, italic, size), ...]"""
    p = doc.add_paragraph(style="List Paragraph")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.style.paragraph_format.left_indent = Inches(0.25)
    # Add bullet marker manually
    pPr = p._p.get_or_add_pPr()
    numPr = OxmlElement("w:numPr")
    ilvl = OxmlElement("w:ilvl"); ilvl.set(qn("w:val"), "0")
    numId = OxmlElement("w:numId"); numId.set(qn("w:val"), "1")
    numPr.append(ilvl); numPr.append(numId); pPr.append(numPr)
    for text, bold, italic, size in parts:
        r = p.add_run(text)
        r.bold = bold; r.italic = italic; r.font.name = FONT; r.font.size = Pt(size)
    return p

def simple_bullet(text, bold=False, size=12):
    return bullet([(text, bold, False, size)])

def key_term(term, definition):
    return bullet([(term, True, False, 12), (definition, False, False, 12)])

def fig_caption(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.bold = True; r.font.name = FONT; r.font.size = Pt(10.5)

def add_pic(filename, caption, width=5.8):
    path = os.path.join(GRAPHS, filename)
    if os.path.exists(path):
        doc.add_picture(path, width=Inches(width))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    else:
        p = doc.add_paragraph(f"[Chart: {filename} not found]")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fig_caption(caption)
    doc.add_paragraph()

def add_table(headers, rows, col_widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    # Header row
    hrow = table.rows[0]
    for i, h in enumerate(headers):
        cell = hrow.cells[i]
        cell.text = ""
        # Shading: dark navy #1F4E79
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), "1F4E79")
        tcPr.append(shd)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(h)
        run.bold = True; run.font.name = FONT
        run.font.size = Pt(9); run.font.color.rgb = RGBColor(255, 255, 255)
    # Data rows
    for ri, row_data in enumerate(rows):
        row = table.add_row()
        # Alternate row shading
        fill_color = "D6E4F0" if ri % 2 == 0 else "FFFFFF"
        for ci, val in enumerate(row_data):
            cell = row.cells[ci]
            cell.text = ""
            tcPr = cell._tc.get_or_add_tcPr()
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), fill_color)
            tcPr.append(shd)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            run = p.add_run(str(val))
            run.font.name = FONT; run.font.size = Pt(9)
    # Set column widths
    if col_widths:
        for row in table.rows:
            for i, cell in enumerate(row.cells):
                if i < len(col_widths):
                    cell.width = Inches(col_widths[i])
    # Border
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else OxmlElement("w:tblPr")
    borders = OxmlElement("w:tblBorders")
    for border_name in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        b = OxmlElement(f"w:{border_name}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), "4")
        b.set(qn("w:color"), "1F4E79")
        borders.append(b)
    tblPr.append(borders)
    return table

def toc_line(num, title, page):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    # Set tab stop
    pf = p.paragraph_format
    r = p.add_run(f"{num}.  {title}")
    r.font.name = FONT; r.font.size = Pt(12)
    r2 = p.add_run(f"\t{page}")
    r2.font.name = FONT; r2.font.size = Pt(12)

# ════════════════════════════════════════════════════════════════════════════
# PAGE 1 – COVER
# ════════════════════════════════════════════════════════════════════════════
doc.add_paragraph()
doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Statistical Analysis of Superstore Sales,\nProfitability and Customer Patterns Using R")
r.bold = True; r.font.name = FONT; r.font.size = Pt(15)

doc.add_paragraph()
ctr("A Project Report Submitted by", bold=True, size=14)
ctr("Yashrajsinh Jadeja – [92400198031]", bold=True, size=14)
ctr("Subject Name and Code: Statistics Essentials for AI & Data Science [01AS0503]", bold=True, size=14)
doc.add_paragraph()
ctr("in partial fulfilment for the award of the degree of", bold=True, size=14)
ctr("Bachelor of Science", bold=True, size=14)
ctr("in", bold=True, size=14)
ctr("Artificial Intelligence & Data Sciences", bold=True, size=14)
doc.add_paragraph()
ctr("Faculty of Engineering and Technology", bold=True, size=14)
ctr("Marwadi University, Rajkot", bold=True, size=14)
ctr("2026-27", bold=True, size=14)
doc.add_paragraph()
doc.add_paragraph()
ctr("Faculty of Engineering and Technology", bold=True, size=14)
ctr("Marwadi University", bold=True, size=14)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("Department of Computer Engineering – Artificial Intelligence")
r.font.name = FONT; r.font.size = Pt(13)

ctr("2026-27", bold=True, size=14)

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# PAGE 2 – CERTIFICATE
# ════════════════════════════════════════════════════════════════════════════
doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("CERTIFICATE")
r.bold = True; r.font.name = FONT; r.font.size = Pt(16)

doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
r1 = p.add_run("This is to certify that the project entitled ")
r1.font.name = FONT; r1.font.size = Pt(12)
r2 = p.add_run("Statistical Analysis of Superstore Sales, Profitability and Customer Patterns Using R")
r2.bold = True; r2.font.name = FONT; r2.font.size = Pt(12)
r3 = p.add_run(" has been carried out by ")
r3.font.name = FONT; r3.font.size = Pt(12)
r4 = p.add_run("Yashrajsinh Jadeja – [92400198031]")
r4.bold = True; r4.font.name = FONT; r4.font.size = Pt(12)
r5 = p.add_run(" under my guidance in partial fulfilment of the degree of Faculty of Engineering and Technology of Marwadi University, Rajkot during the academic year 2026-27.")
r5.font.name = FONT; r5.font.size = Pt(12)

doc.add_paragraph()
doc.add_paragraph()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
r = p.add_run("Date: ____________________")
r.bold = True; r.font.name = FONT; r.font.size = Pt(12)

doc.add_paragraph()
doc.add_paragraph()

for line in ["Faculty Name & Signature", "Prof. Rushi Gosai", "_______________________"]:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run(line)
    r.font.name = FONT; r.font.size = Pt(12)
    if line == "Faculty Name & Signature":
        r.bold = True

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# TABLE OF CONTENTS
# ════════════════════════════════════════════════════════════════════════════
doc.add_heading("Table of Contents", level=1)

toc_entries = [
    (1, "Introduction", 4),
    (2, "Project Aim and Objectives", 5),
    (3, "Dataset Description", 6),
    (4, "Data Cleaning and Preparation", 7),
    (5, "Statistical Analysis – Descriptive Statistics", 8),
    (6, "Category, Region and Segment Analysis", 9),
    (7, "Statistical Visualizations", 10),
    (8, "Correlation and Regression Analysis", 14),
    (9, "Returns Data-Quality Assessment", 15),
    (10, "Findings and Insights", 16),
    (11, "Conclusion", 17),
    (12, "References", 18),
]
for num, title, page in toc_entries:
    toc_line(num, title, page)

doc.add_paragraph()

# List of Figures
doc.add_heading("List of Figures", level=1)
add_table(
    headers=["Figure No.", "Figure Description", "Page No."],
    rows=[
        ["Figure 7.1", "Total Sales by Product Category (Bar Chart)", "10"],
        ["Figure 7.2", "Sales Share by Customer Segment (Donut Chart)", "11"],
        ["Figure 7.3", "Monthly Sales Trend 2019–2020 (Line Chart)", "11"],
        ["Figure 7.4", "Distribution of Sales Values (Histogram)", "12"],
        ["Figure 7.5", "Profit Distribution by Category (Box Plot)", "12"],
        ["Figure 7.6", "Sales vs. Profit Relationship (Scatter Plot)", "13"],
        ["Figure 7.7", "Profit by Region and Category (Grouped Bar Chart)", "13"],
    ],
    col_widths=[1.0, 4.5, 1.0]
)

doc.add_paragraph()

# List of Tables
doc.add_heading("List of Tables", level=1)
add_table(
    headers=["Table No.", "Table Description", "Page No."],
    rows=[
        ["Table 3.1", "Structure of the Orders table", "6"],
        ["Table 3.2", "Structure of the Returns table", "6"],
        ["Table 5.1", "Descriptive statistics – Sales, Profit and Quantity", "8"],
        ["Table 6.1", "Summary by Product Category", "9"],
        ["Table 6.2", "Summary by Region", "9"],
        ["Table 6.3", "Summary by Customer Segment", "10"],
        ["Table 8.1", "Pearson Correlation Matrix", "14"],
        ["Table 8.2", "Linear Regression Results (Profit ~ Sales)", "15"],
        ["Table 9.1", "Returns data-quality assessment", "15"],
    ],
    col_widths=[1.0, 4.5, 1.0]
)

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# 1. INTRODUCTION
# ════════════════════════════════════════════════════════════════════════════
doc.add_heading("1. Introduction", level=1)

norm("Key Terms", bold=True)
key_term("Statistics – ", "The science of collecting, organising, analysing and interpreting numerical data to discover patterns and make decisions.")
key_term("R Programming – ", "A free, open-source language designed specifically for statistical computing and data visualisation, widely used in academia and data science.")
key_term("Descriptive Statistics – ", "Numerical summaries (mean, median, standard deviation) that describe the main features of a dataset.")
key_term("Correlation – ", "A statistical measure that shows the strength and direction of a linear relationship between two numeric variables.")
key_term("Regression – ", "A statistical method that estimates the relationship between a dependent variable (Profit) and one or more independent variables (Sales).")

doc.add_paragraph()
norm("Retail businesses generate thousands of transactions every month. The real value of this data lies in turning it into decisions: which product categories earn the most profit, which regions underperform, and where cost structures quietly erode margins. Statistical analysis using R makes this possible — transforming raw spreadsheet data into evidence-based business insights through reproducible, well-documented code.")
doc.add_paragraph()
norm("This project applies the complete end-to-end statistics workflow — dataset selection, data cleaning, feature engineering, descriptive analysis, grouped comparisons, visual storytelling through ggplot2 charts, Pearson correlation analysis, and simple linear regression — to the Superstore retail dataset spanning January 2019 to December 2020. Every step is coded in R, every output is generated from the actual data, and every chart is explained in terms of its statistical meaning and business implication.")
doc.add_paragraph()
norm("The subject of this project is ", italic=False)
p = doc.paragraphs[-1]
r = p.add_run("Statistics Essentials for AI & Data Science using R")
r.bold = True; r.font.name = FONT; r.font.size = Pt(12)
r2 = p.add_run(", and the work demonstrates how foundational statistical concepts — central tendency, dispersion, skewness, correlation, and regression — connect to real data-driven business questions.")
r2.font.name = FONT; r2.font.size = Pt(12)

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# 2. PROJECT AIM AND OBJECTIVES
# ════════════════════════════════════════════════════════════════════════════
doc.add_heading("2. Project Aim and Objectives", level=1)

norm("Key Terms", bold=True)
key_term("Objective – ", "A specific, measurable task that together moves the project toward its aim.")
key_term("Insight – ", "A useful finding from the data that helps a business make a better decision.")
key_term("ggplot2 – ", "An R package that builds statistical graphics from a layered grammar of charts, scales, and themes.")

doc.add_paragraph()
norm_mix([
    ("Aim: ", True, False, 12),
    ("To perform a complete statistical analysis of the Superstore retail dataset using R, produce seven publication-quality visualizations, interpret all results in statistical and business terms, and present findings in a structured academic report.", False, False, 12)
])

doc.add_paragraph()
norm("Objectives", bold=True)
objectives = [
    "To import, inspect and document both the Orders and Returns worksheets from the Excel workbook.",
    "To perform a thorough data-quality audit: check for missing values, duplicate rows, incorrect data types and date range consistency.",
    "To clean and prepare the Orders data, rename malformed column headers, convert data types, and engineer temporal variables (year, month, year-month).",
    "To calculate descriptive statistics — mean, median, standard deviation, variance, minimum, maximum, range and IQR — for Sales, Profit and Quantity.",
    "To compare total sales, profit and quantity across product categories, geographic regions and customer segments using grouped summaries.",
    "To create seven statistical visualizations using ggplot2 and export them as 300 DPI PNG files.",
    "To measure and interpret the Pearson correlation between Sales, Profit and Quantity.",
    "To build and interpret a simple linear regression model (Profit ~ Sales).",
    "To assess whether the Returns worksheet can be reliably linked to the Orders worksheet and document the data-quality finding.",
    "To compile all results into a structured academic report with real outputs and chart-level interpretations.",
]
for obj in objectives:
    simple_bullet(obj)

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# 3. DATASET DESCRIPTION
# ════════════════════════════════════════════════════════════════════════════
doc.add_heading("3. Dataset Description", level=1)

norm("Key Terms", bold=True)
key_term("Dataset – ", "A structured collection of data, typically arranged in rows and columns, where each row represents one record.")
key_term("Fact Table – ", "The main table that stores business transactions, such as individual order lines.")
key_term("Data Type – ", "The kind of value a column holds, such as text, whole number, decimal or date.")

doc.add_paragraph()
norm("The Superstore dataset is a widely used retail analytics dataset representing orders placed at a fictional US-based office supply and technology retailer. The Excel workbook contains two worksheets: Orders and Returns.")

doc.add_heading("3.1 Orders Table", level=2)
norm("The Orders table is the primary data source for all statistical analysis in this project. It contains 5,899 rows, where each row represents one order-line — a single product purchased within an order. One order can contain multiple lines.")
doc.add_paragraph()
norm("Table 3.1: Structure of the Orders table", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_table(
    headers=["Column", "Data Type", "What It Represents"],
    rows=[
        ["Row ID", "Whole number", "Sequential identifier of each order-line"],
        ["Order ID", "Text", "Unique reference of the full customer order"],
        ["Order Date", "Date", "Date the customer placed the order"],
        ["Ship Date", "Date", "Date the order was dispatched"],
        ["Ship Mode", "Text", "Shipping class: Standard, Second, First, Same Day"],
        ["Customer ID", "Text", "Unique reference for the customer"],
        ["Customer Name", "Text", "Full name of the customer"],
        ["Segment", "Text (factor)", "Consumer, Corporate, or Home Office"],
        ["Country", "Text", "Always United States in this dataset"],
        ["City", "Text", "City of delivery"],
        ["State", "Text", "US state of delivery"],
        ["Region", "Text (factor)", "Central, East, South, West"],
        ["Product ID", "Text", "Unique product reference code"],
        ["Category", "Text (factor)", "Furniture, Office Supplies, or Technology"],
        ["Sub-Category", "Text", "Detailed product sub-group (e.g. Chairs, Phones)"],
        ["Product Name", "Text", "Full product description"],
        ["Sales", "Decimal", "Revenue from the order-line in USD"],
        ["Quantity", "Whole number", "Number of units ordered"],
        ["Profit", "Decimal", "Profit or loss from the order-line in USD"],
    ],
    col_widths=[1.4, 1.2, 3.9]
)

doc.add_paragraph()
doc.add_heading("3.2 Returns Table", level=2)
norm("The Returns table lists orders that customers returned. It has 800 rows and 2 columns.")
doc.add_paragraph()
norm("Table 3.2: Structure of the Returns table", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_table(
    headers=["Column", "Data Type", "What It Represents"],
    rows=[
        ["Returned", "Text", "Always 'Yes' — confirms this order was returned"],
        ["Order ID", "Text", "The Order ID of the returned order"],
    ],
    col_widths=[1.4, 1.2, 3.9]
)
doc.add_paragraph()
norm("IMPORTANT — Data quality warning: The Order IDs in the Returns sheet begin with years 2015–2018, while the Orders sheet contains IDs from 2019–2020. This means zero records match across the two sheets, making a return-rate calculation impossible for this workbook. See Section 9 for the full assessment.", bold=False, italic=True)

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# 4. DATA CLEANING AND PREPARATION
# ════════════════════════════════════════════════════════════════════════════
doc.add_heading("4. Data Cleaning and Preparation", level=1)

norm("Key Terms", bold=True)
key_term("Data Cleaning – ", "The process of detecting and fixing errors, inconsistencies and formatting problems in raw data before analysis.")
key_term("Feature Engineering – ", "Creating new, more useful columns from existing ones (e.g. extracting year and month from a date column).")
key_term("Factor – ", "A categorical variable in R that stores a fixed set of unique values, such as the three product categories.")

doc.add_paragraph()
norm("All cleaning steps were performed in R using dplyr and lubridate. No external tools were used. The full code is in R_Scripts/superstore_analysis.R.")

doc.add_heading("4.1 Column Renaming", level=2)
norm("The first column in the Orders sheet carried a corrupted header 'Row ID+O6G3A1:R6' — an artifact of a cell-reference formula being saved as a column name in Excel. It was detected programmatically and renamed to 'Row_ID'. This was the only header error in the workbook.")

doc.add_heading("4.2 Data Type Conversion", level=2)
norm("Order Date and Ship Date were imported as text by readxl in some environments and were explicitly cast to R Date class using as.Date(). Sales, Profit and Quantity were confirmed as numeric using as.numeric(). Category, Region and Segment were converted to factors using as.factor() so that R can apply group-level operations correctly.")

doc.add_heading("4.3 Data Quality Audit", level=2)
norm("The following checks were run and the results are shown below.")
doc.add_paragraph()
add_table(
    headers=["Check", "Orders Result", "Returns Result"],
    rows=[
        ["Total rows", "5,899", "800"],
        ["Total columns", "19", "2"],
        ["Missing values", "0 cells across all 19 columns", "0 cells"],
        ["Exact duplicate rows", "0 duplicates", "504 duplicate rows found"],
        ["Date range", "02 Jan 2019 – 30 Dec 2020", "No date column"],
        ["Rows removed", "None — data is clean", "Sheet excluded from analysis"],
    ],
    col_widths=[2.0, 2.5, 2.0]
)
doc.add_paragraph()
norm("The Orders sheet is completely clean — no rows were removed. The 504 duplicate rows in the Returns sheet further confirm that this sheet should not be used for quantitative analysis without a corrected source file.")

doc.add_heading("4.4 Feature Engineering — New Columns Created", level=2)
norm("Three time-related columns were added to the Orders data frame to enable monthly trend analysis:")
doc.add_paragraph()
add_table(
    headers=["New Column", "Derived From", "Example Value", "Purpose"],
    rows=[
        ["Order_Year", "Order Date", "2019 or 2020", "Year-level grouping and comparison"],
        ["Order_Month", "Order Date", "Jan, Feb … Dec", "Month-label axis in charts"],
        ["Year_Month", "Order Date", "2019-01-01", "Monthly aggregation using floor_date()"],
    ],
    col_widths=[1.3, 1.3, 1.3, 2.6]
)

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# 5. DESCRIPTIVE STATISTICS
# ════════════════════════════════════════════════════════════════════════════
doc.add_heading("5. Statistical Analysis – Descriptive Statistics", level=1)

norm("Key Terms", bold=True)
key_term("Mean – ", "The arithmetic average. Sensitive to extreme values (outliers).")
key_term("Median – ", "The middle value when all values are sorted. A robust measure, unaffected by extreme values.")
key_term("Standard Deviation (SD) – ", "Measures how spread out values are around the mean. Higher SD = more spread.")
key_term("Variance – ", "The squared standard deviation. Gives the same information as SD in a different unit.")
key_term("IQR (Interquartile Range) – ", "The range of the middle 50% of data (Q3 minus Q1). Resistant to outliers.")
key_term("Skewness – ", "When Mean > Median, the distribution is right-skewed, meaning a few very high values pull the mean upward.")

doc.add_paragraph()
norm("Descriptive statistics summarise the central tendency and spread of the three numeric variables across all 5,899 order-line records in the Orders sheet. Statistics were computed using sapply() with sd(), var(), mean(), median() and range() in R.")
doc.add_paragraph()
norm("Table 5.1: Descriptive Statistics – Sales, Profit and Quantity", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_table(
    headers=["Statistic", "Sales (USD)", "Profit (USD)", "Quantity (Units)"],
    rows=[
        ["Mean",          "$227.57",    "$29.71",        "3.78"],
        ["Median",        "$53.42",     "$8.50",         "3.00"],
        ["Std Deviation", "$622.99",    "$259.63",       "2.21"],
        ["Variance",      "$388,111",   "$67,409",       "4.90"],
        ["Minimum",       "$0.44",      "–$6,599.98",    "1"],
        ["Maximum",       "$17,499.95", "$8,399.98",     "14"],
        ["Range",         "$17,499.51", "$14,999.95",    "13"],
        ["IQR",           "$188.57",    "$26.82",        "3.00"],
    ],
    col_widths=[1.8, 1.8, 1.8, 1.8]
)
doc.add_paragraph()
norm("Sales Interpretation: The mean ($227.57) is more than four times the median ($53.42). This confirms strong right-skewness — the majority of transactions are small-value order lines, while a small number of very large orders (up to $17,499.95) pull the mean sharply upward. For reporting a 'typical' transaction, the median is the better measure.", italic=True)
doc.add_paragraph()
norm("Profit Interpretation: Profit ranges from –$6,599.98 (a significant loss on a single order-line) to +$8,399.98 (a large gain), with a standard deviation of $259.63. The IQR of only $26.82 means the central 50% of transactions cluster tightly, but extreme outliers — especially large losses — exist. These are predominantly Furniture items sold with deep discounts.", italic=True)
doc.add_paragraph()
norm("Quantity Interpretation: Quantity is narrowly distributed with mean 3.78 and median 3.00 units. The near-equal mean and median indicate a relatively symmetric distribution with no major outliers — quantities behave consistently across all transaction types.", italic=True)

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# 6. CATEGORY, REGION AND SEGMENT ANALYSIS
# ════════════════════════════════════════════════════════════════════════════
doc.add_heading("6. Category, Region and Segment Analysis", level=1)

norm("Key Terms", bold=True)
key_term("Grouped Summary – ", "Aggregating data within each group (e.g. each Region) to compute totals or averages for that group using group_by() and summarise() in dplyr.")
key_term("Profit Margin – ", "Total Profit ÷ Total Sales × 100. Expresses how many cents of profit are earned from each dollar of sales.")

doc.add_paragraph()
norm("Grouped comparisons were computed using dplyr's group_by() and summarise() functions. These reveal which business dimensions drive revenue and profit.")

doc.add_heading("6.1 Analysis by Product Category", level=2)
norm("Table 6.1: Summary by Product Category", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_table(
    headers=["Category", "Total Sales (USD)", "Total Profit (USD)", "Total Qty", "Profit Margin (%)"],
    rows=[
        ["Technology",       "$498,095", "$90,458",  "4,061",  "18.2%"],
        ["Office Supplies",  "$430,037", "$74,798", "13,622", "17.4%"],
        ["Furniture",        "$414,289",  "$9,978",  "4,630",   "2.4%"],
    ],
    col_widths=[1.5, 1.5, 1.5, 0.9, 1.4]
)
doc.add_paragraph()
norm("Finding: Technology is the strongest category — highest sales and highest absolute profit with an 18.2% margin. Office Supplies follows closely and also has a healthy margin. Furniture is a critical problem: despite generating $414,289 in sales (similar to the other categories), it earns only $9,978 in profit — a margin of just 2.4%. This suggests excessive discounting, high product acquisition costs, or high return rates within Furniture.", italic=True)

doc.add_heading("6.2 Analysis by Geographic Region", level=2)
norm("Table 6.2: Summary by Region", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_table(
    headers=["Region", "Total Sales (USD)", "Total Profit (USD)", "Profit Margin (%)"],
    rows=[
        ["West",    "$437,609", "$67,861", "15.5%"],
        ["East",    "$393,769", "$53,372", "13.6%"],
        ["Central", "$294,528", "$27,450",  "9.3%"],
        ["South",   "$216,516", "$26,552", "12.3%"],
    ],
    col_widths=[1.5, 1.8, 1.8, 1.7]
)
doc.add_paragraph()
norm("Finding: The West region leads in both total revenue ($437,609) and profitability (15.5% margin). The Central region is a concern — despite generating $294,528 in sales, its margin is the lowest at 9.3%. The South generates the smallest total sales but maintains a reasonable margin of 12.3%.", italic=True)

doc.add_heading("6.3 Analysis by Customer Segment", level=2)
norm("Table 6.3: Summary by Customer Segment", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_table(
    headers=["Segment", "Total Sales (USD)", "Total Profit (USD)", "Sales Share (%)"],
    rows=[
        ["Consumer",    "$628,769", "$81,339", "46.8%"],
        ["Corporate",   "$448,954", "$57,778", "33.4%"],
        ["Home Office", "$264,698", "$36,118", "19.7%"],
    ],
    col_widths=[1.5, 1.8, 1.8, 1.7]
)
doc.add_paragraph()
norm("Finding: Consumer is by far the largest segment, contributing 46.8% of total revenue ($628,769) and the highest absolute profit. Corporate accounts for 33.4%. All three segments are profitable, with no segment operating at an overall loss. Home Office, while smallest, still contributes a solid $36,118 in profit.", italic=True)

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# 7. STATISTICAL VISUALIZATIONS
# ════════════════════════════════════════════════════════════════════════════
doc.add_heading("7. Statistical Visualizations", level=1)

norm("Key Terms", bold=True)
key_term("Bar Chart – ", "Shows the total (or count) for each category as a rectangular bar. Good for comparing totals across groups.")
key_term("Donut/Pie Chart – ", "Shows proportional shares of a whole. Best used when comparing the composition of a single total.")
key_term("Line Chart – ", "Connects data points over time to reveal trends and seasonality.")
key_term("Histogram – ", "Shows the frequency distribution of a continuous variable by grouping values into bins.")
key_term("Box Plot – ", "Displays the median, IQR (box), and outliers of a distribution. Ideal for comparing spread across groups.")
key_term("Scatter Plot – ", "Plots one variable against another to reveal direction and strength of their relationship.")

doc.add_paragraph()
norm("Seven statistical visualizations were created using ggplot2 and exported as 300 DPI PNG files to the Graphs/ folder. Each chart is explained in both statistical and business terms below.")
doc.add_paragraph()

# Figure 7.1
doc.add_heading("Figure 7.1 – Total Sales by Product Category (Bar Chart)", level=2)
add_pic("01_sales_by_category.png", "Figure 7.1: Total Sales by Product Category (Bar Chart)", width=5.8)
norm("How to read this chart: Each bar represents the total sales revenue aggregated across all 5,899 order-lines for that product category. The bars are sorted from highest to lowest sales. Dollar labels are placed above each bar for quick reading.")
doc.add_paragraph()
norm("Statistical interpretation: The three categories have similar total sales volumes (all between $414K and $498K), but — critically — their profitability differs dramatically. As shown in Table 6.1, Technology earns 18.2% margin on its $498K in sales, while Furniture earns only 2.4% on a comparable sales base. Sales volume alone does not determine business health — margin is what matters.")
doc.add_paragraph()
norm("Business insight: Technology is the star category. The business should invest in growing Technology sales. Furniture should be reviewed for pricing and discount policy urgently, since it ties up similar revenue to Technology but delivers almost no return.", italic=True)
doc.add_paragraph()

# Figure 7.2
doc.add_heading("Figure 7.2 – Sales Share by Customer Segment (Donut Chart)", level=2)
add_pic("02_sales_by_segment.png", "Figure 7.2: Sales Share by Customer Segment (Donut Chart)", width=5.0)
norm("How to read this chart: The donut chart shows what percentage of total sales each customer segment contributes. Percentage labels are embedded within each arc for easy reading.")
doc.add_paragraph()
norm("Statistical interpretation: Consumer (46.8%), Corporate (33.4%) and Home Office (19.7%) together account for 100% of sales. This is a compositional chart — the parts add to the whole. The Consumer segment's near-50% share means that any trend affecting consumer-type customers has the largest impact on overall business performance.")
doc.add_paragraph()
norm("Business insight: The Consumer segment is the revenue backbone. Marketing campaigns, loyalty programmes, and product range decisions should prioritise Consumer preferences. Corporate is a strong second segment worth developing further.", italic=True)
doc.add_paragraph()

# Figure 7.3
doc.add_heading("Figure 7.3 – Monthly Sales Trend 2019–2020 (Time Series Line Chart)", level=2)
add_pic("03_monthly_sales_trend.png", "Figure 7.3: Monthly Sales Trend 2019–2020 (Time Series Line Chart)", width=5.8)
norm("How to read this chart: Each point represents the total sales for one calendar month. The line connects points chronologically from January 2019 to December 2020. Red dots mark each data point; the blue line shows the trend over time.")
doc.add_paragraph()
norm("Statistical interpretation: This is a time-series plot of monthly aggregated sales. Seasonal patterns — repeated rises and falls at the same months across years — are clearly visible. Peaks occur in September through November both years, consistent with year-end corporate procurement cycles. A secondary peak appears in March–April.")
doc.add_paragraph()
norm("Business insight: Sales are not uniform throughout the year. Inventory, staffing and marketing budgets should be scaled up ahead of the Q3–Q4 seasonal peak. 2020 generally maintained or exceeded 2019 levels, confirming year-on-year growth.", italic=True)
doc.add_paragraph()

# Figure 7.4
doc.add_heading("Figure 7.4 – Distribution of Sales Values (Histogram)", level=2)
add_pic("04_sales_histogram.png", "Figure 7.4: Distribution of Sales Values (Histogram)", width=5.8)
norm("How to read this chart: The x-axis shows sales values (truncated at the 99th percentile to prevent a few extreme orders from compressing the chart). The y-axis shows how many order-lines fall in each bin. Vertical lines mark the Mean (red dashed) and Median (green solid).")
doc.add_paragraph()
norm("Statistical interpretation: The histogram reveals strong right-skewness. The vast majority of transactions cluster near $0–$200, with the distribution tail stretching far to the right. The Mean ($227.57) lies well to the right of the Median ($53.42), which is the hallmark of a right-skewed distribution. This confirms that a relatively small number of very high-value orders drive a disproportionate share of total revenue.")
doc.add_paragraph()
norm("Business insight: The 'typical' transaction (median) is a $53 order-line, not a $228 one. When forecasting or setting sales targets, using the mean as the typical order value would be misleading. The business should separately track its high-value orders (top 1–5%) as they represent concentrated revenue risk.", italic=True)
doc.add_paragraph()

# Figure 7.5
doc.add_heading("Figure 7.5 – Profit Distribution by Category (Box Plot)", level=2)
add_pic("05_profit_boxplot.png", "Figure 7.5: Profit Distribution Across Categories (Box Plot)", width=5.8)
norm("How to read this chart: Each box shows the IQR (middle 50% of profits) for that category. The horizontal line inside the box is the median profit. Whiskers extend to 1.5× IQR. Red dots beyond the whiskers are statistical outliers — individual order-lines with unusually large profits or losses. The dashed line at $0 marks the break-even point.")
doc.add_paragraph()
norm("Statistical interpretation: All three categories have medians above $0, but their spread and outlier patterns differ significantly. Furniture has the widest box and the most outliers below the $0 line — meaning many Furniture order-lines generate losses. Technology and Office Supplies have tighter, more positive distributions, with far fewer loss-generating outliers.")
doc.add_paragraph()
norm("Business insight: Furniture's profit problem is not just average — it has individual transactions generating losses of several hundred dollars. These are likely caused by large discount rates or high product return rates. Each Furniture loss should be investigated at the sub-category level (Tables are typically the worst offender).", italic=True)
doc.add_paragraph()

# Figure 7.6
doc.add_heading("Figure 7.6 – Sales vs. Profit Relationship (Scatter Plot)", level=2)
add_pic("06_sales_vs_profit.png", "Figure 7.6: Relationship Between Sales and Profit (Scatter Plot with Linear Fit)", width=5.8)
norm("How to read this chart: Each point represents one order-line, plotted by its Sales value (x-axis) and Profit value (y-axis). The red regression line is the best-fit straight line through all 5,899 points. The shaded band around the line is the 95% confidence interval — showing the statistical uncertainty around the fitted line.")
doc.add_paragraph()
norm("Statistical interpretation: The upward slope of the regression line confirms a moderate positive linear relationship between Sales and Profit (Pearson r = 0.5858). However, the considerable scatter above and below the line — including points with positive Sales but negative Profit — demonstrates that Sales alone does not fully predict Profit. High-sales, low-profit points are visible, likely representing discounted Furniture orders.")
doc.add_paragraph()
norm("Business insight: Bigger orders tend to generate more profit — but not always. The scatter confirms that some product lines or discounting practices destroy margin even on large orders. The linear model (Profit = -25.86 + 0.244 × Sales) predicts that for every additional $1 in sales, approximately $0.24 in profit is generated on average.", italic=True)
doc.add_paragraph()

# Figure 7.7
doc.add_heading("Figure 7.7 – Profit by Region and Category (Grouped Bar Chart)", level=2)
add_pic("07_profit_by_region_category.png", "Figure 7.7: Total Profit by Region and Category (Grouped Bar Chart)", width=5.8)
norm("How to read this chart: Bars are grouped by Region on the x-axis. Within each region group, three bars represent the three product categories (colour-coded). The y-axis shows total profit in USD. This is the most granular comparative chart — combining two categorical dimensions simultaneously.")
doc.add_paragraph()
norm("Statistical interpretation: The chart shows that Technology and Office Supplies are profitable in every region. Furniture, however, earns negligible or near-zero profit in all four regions, confirming that the Furniture profitability problem is systemic — not confined to one geography. The West region is consistently the most profitable region across all categories.")
doc.add_paragraph()
norm("Business insight: Since Furniture underperforms uniformly across all regions, the problem is not regional management — it is a category-level pricing and cost structure issue. The Central region, combined with Furniture, represents the worst margin combination in the entire dataset.", italic=True)

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# 8. CORRELATION AND REGRESSION ANALYSIS
# ════════════════════════════════════════════════════════════════════════════
doc.add_heading("8. Correlation and Regression Analysis", level=1)

norm("Key Terms", bold=True)
key_term("Pearson Correlation (r) – ", "A value between –1 and +1 that measures the strength and direction of a linear relationship between two numeric variables. r = +1 means perfect positive relationship, r = 0 means no linear relationship, r = –1 means perfect negative relationship.")
key_term("R² (R-squared) – ", "In regression, R² is the proportion of variation in the dependent variable (Profit) that is explained by the independent variable (Sales). R² = 0.343 means Sales explains 34.3% of the variation in Profit.")
key_term("Slope (Coefficient) – ", "In the regression equation Profit = a + b × Sales, b (the slope) tells us how much Profit changes for each additional $1 in Sales.")
key_term("p-value – ", "The probability that the observed relationship is due to chance. p < 0.05 is conventionally considered statistically significant.")

doc.add_paragraph()
doc.add_heading("8.1 Pearson Correlation Matrix", level=2)
norm("Pearson correlation was computed between Sales, Profit and Quantity using cor() with method = 'pearson' and use = 'complete.obs'.")
doc.add_paragraph()
norm("Table 8.1: Pearson Correlation Matrix", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_table(
    headers=["Variable Pair", "Pearson r", "Strength", "Direction"],
    rows=[
        ["Sales ↔ Profit",    "0.5858", "Moderate", "Positive"],
        ["Sales ↔ Quantity",  "0.1915", "Weak",     "Positive"],
        ["Profit ↔ Quantity", "0.0748", "Negligible","Positive"],
    ],
    col_widths=[2.0, 1.2, 1.4, 1.4]
)
doc.add_paragraph()
norm("Sales–Profit (r = 0.5858): This is the most meaningful correlation in the dataset. A moderate positive relationship exists — as sales value increases, profit tends to increase. However, the correlation is far from perfect (r ≠ 1) because discounting and product category differences cause some high-sales order-lines to generate low or negative profit.")
doc.add_paragraph()
norm("Sales–Quantity (r = 0.1915): A weak positive relationship. Selling more units is weakly associated with higher sales value, but unit price variation across products makes this relationship loose.")
doc.add_paragraph()
norm("Profit–Quantity (r = 0.0748): Near-zero — essentially no linear relationship. The number of units sold provides almost no information about whether the transaction is profitable.")
doc.add_paragraph()
norm("IMPORTANT: Correlation does not imply causation. The fact that Sales and Profit are correlated does not mean that simply increasing sales revenue will increase profit — other factors (product mix, discounting, logistics costs) are also at work.", bold=True)

doc.add_heading("8.2 Simple Linear Regression: Profit ~ Sales", level=2)
norm("A simple linear regression model was fitted in R using lm(Profit ~ Sales, data = orders).")
doc.add_paragraph()
norm("Table 8.2: Linear Regression Results", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_table(
    headers=["Parameter", "Value", "Interpretation"],
    rows=[
        ["Intercept (a)",         "–25.86",   "Predicted profit when Sales = $0 (baseline)"],
        ["Slope (b)",             "0.2442",   "For every additional $1 in Sales, Profit increases by ~$0.24 on average"],
        ["R² (R-squared)",        "0.3432",   "Sales explains 34.3% of the variation in Profit"],
        ["Adjusted R²",           "0.3431",   "Adjusted for the number of predictors (virtually the same)"],
        ["p-value (slope)",       "< 2.2e-16","Extremely significant — the relationship is not by chance"],
        ["F-statistic",           "3,081",    "Overall model is statistically significant"],
        ["Residual Std Error",    "$210.40",  "Average prediction error of the model"],
    ],
    col_widths=[2.0, 1.4, 3.1]
)
doc.add_paragraph()
norm("Regression equation: Profit = –25.86 + 0.2442 × Sales", bold=True)
doc.add_paragraph()
norm("Interpretation: The model is statistically significant (p < 2.2e-16), confirming that the positive Sales–Profit relationship is real, not random. For every additional $1 in sales, the model predicts approximately $0.24 in additional profit. However, R² = 0.343 means that 65.7% of the variation in Profit is driven by factors not captured in this model — including product category, discount rates, regional costs, and product-level margin differences. This confirms the need for a multivariate analysis to fully understand profit drivers.")

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# 9. RETURNS DATA-QUALITY ASSESSMENT
# ════════════════════════════════════════════════════════════════════════════
doc.add_heading("9. Returns Data-Quality Assessment", level=1)

norm("Key Terms", bold=True)
key_term("intersect() – ", "An R function that returns only the values present in both vectors. Used here to find Order IDs that appear in both the Orders and Returns sheets.")
key_term("Return Rate – ", "The proportion of orders that were returned. Can only be computed reliably when Orders and Returns share matching IDs.")

doc.add_paragraph()
norm("The Returns worksheet was assessed to determine whether a return rate could be calculated. The R function intersect() was applied to the unique Order IDs in both sheets.")
doc.add_paragraph()
norm("Table 9.1: Returns Data-Quality Assessment", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_table(
    headers=["Metric", "Result"],
    rows=[
        ["Unique Order IDs in Orders sheet",  "3,002"],
        ["Unique Order IDs in Returns sheet", "296"],
        ["Matching Order IDs (intersect)",    "0 (zero)"],
        ["Duplicate rows in Returns sheet",   "504"],
        ["Order ID prefix in Orders",         "2019-… and 2020-…"],
        ["Order ID prefix in Returns",        "CA-2015-… and US-2015-… (2015–2018 era)"],
        ["Return rate calculated",            "No — would be statistically invalid"],
    ],
    col_widths=[3.5, 3.0]
)
doc.add_paragraph()
norm("OFFICIAL FINDING: The Returns worksheet contains historical Order IDs from an earlier period (approximately 2015–2018) while the Orders worksheet covers 2019–2020. Zero records match between the two sheets. Reporting 296/3,002 as a return rate would be scientifically invalid and misleading, as it would treat unrelated records from different time periods as a matched dataset.", bold=True)
doc.add_paragraph()
norm("Action required: The data provider or teacher should supply a Returns file covering the same 2019–2020 period as the Orders sheet before any return-rate analysis is attempted.")

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# 10. FINDINGS AND INSIGHTS
# ════════════════════════════════════════════════════════════════════════════
doc.add_heading("10. Findings and Insights", level=1)

norm("All findings below are based on actual R outputs generated from the Superstore Dataset.xlsx workbook. No values were invented or estimated.")
doc.add_paragraph()
findings = [
    ("F1 — Best-Selling and Most Profitable Category",
     "Technology generated the highest total sales ($498,095) and highest profit ($90,458) with an 18.2% margin. Technology is the strongest category on both dimensions simultaneously."),
    ("F2 — Furniture is the Critical Problem Category",
     "Despite generating $414,289 in sales (comparable to Technology), Furniture earned only $9,978 in profit — a margin of just 2.4%. Box plots confirm widespread loss-generating transactions within Furniture, particularly visible as negative-profit outliers."),
    ("F3 — West Region Leads Profitability",
     "The West region generated the highest profit ($67,861) with a 15.5% margin. Central is the weakest at 9.3% margin, suggesting pricing or cost inefficiency that needs investigation."),
    ("F4 — Consumer Segment Dominates Revenue",
     "The Consumer segment contributed 46.8% of total sales ($628,769) and the highest absolute profit ($81,339). All three segments are profitable — no segment operates at a net loss."),
    ("F5 — Sales Distribution is Strongly Right-Skewed",
     "Mean Sales ($227.57) is 4.3× the Median ($53.42), confirming extreme right-skewness. The 'typical' transaction is a $53 order-line. A small number of very large orders drive a disproportionate share of total revenue."),
    ("F6 — Moderate Positive Sales–Profit Correlation",
     "Pearson r = 0.5858 between Sales and Profit. Higher-value orders tend to generate more profit, but the relationship is not perfect — some high-sales orders generate losses, confirming the effect of discounting and product category on margins."),
    ("F7 — Clear Seasonal Sales Pattern",
     "Monthly sales analysis shows consistent peaks in September–November across both 2019 and 2020, consistent with year-end corporate buying cycles. 2020 maintained or exceeded 2019 levels, indicating year-on-year growth."),
    ("F8 — Sales Explains 34.3% of Profit Variation",
     "The regression model (Profit = –25.86 + 0.244 × Sales) is highly significant (p < 2.2e-16) with R² = 0.343. For every additional $1 in sales, approximately $0.24 in profit is predicted. The remaining 65.7% of profit variation is driven by factors beyond sales value alone."),
    ("F9 — Returns Analysis is Impossible Without Corrected Data",
     "Zero Order IDs match between the Orders and Returns worksheets. The Returns sheet covers 2015–2018, while Orders cover 2019–2020. Return-rate calculation using this workbook would produce a statistically meaningless and misleading figure."),
]
for title, text in findings:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(title + "\n")
    r.bold = True; r.font.name = FONT; r.font.size = Pt(12)
    r2 = p.add_run(text)
    r2.font.name = FONT; r2.font.size = Pt(12)

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# 11. CONCLUSION
# ════════════════════════════════════════════════════════════════════════════
doc.add_heading("11. Conclusion", level=1)

norm("This project successfully applied a complete end-to-end statistical analysis workflow to the Superstore retail dataset using R. The data was imported from Excel using readxl, thoroughly audited for quality, cleaned, and enriched with temporal variables before statistical analysis was performed across six analytical dimensions.")
doc.add_paragraph()
norm("Descriptive statistics revealed that Sales and Profit distributions are strongly right-skewed, driven by a small number of high-value transactions. Among the three product categories, Technology emerged as the leader in both revenue ($498,095) and profitability (18.2% margin). Furniture, by contrast, presented a critical margin crisis: $414,289 in sales generating only $9,978 profit (2.4% margin), with widespread loss-making transactions visible in the box plot. The West region was the most profitable geographically, while the Central region showed the lowest margin. The Consumer segment dominated with 46.8% of total sales and the highest absolute profit.")
doc.add_paragraph()
norm("Seven statistical visualizations were created using ggplot2 and interpreted in both statistical and business terms. The monthly trend chart confirmed clear September–November seasonal peaks and year-on-year growth from 2019 to 2020. Pearson correlation analysis found a moderate positive relationship between Sales and Profit (r = 0.5858), and simple linear regression quantified this as approximately $0.24 of additional profit per additional $1 in sales (R² = 0.343, p < 2.2e-16).")
doc.add_paragraph()
norm("The Returns worksheet was assessed and found to have zero matching Order IDs with the Orders worksheet — the two sheets belong to different time periods. Return-rate analysis was therefore correctly excluded and documented as a data-quality limitation.")
doc.add_paragraph()
norm("This project demonstrates that R is a powerful, reproducible tool for statistical analysis and that data-driven decision-making requires not only technical execution, but also critical evaluation of data quality, correct statistical interpretation, and transparent communication of findings and limitations.")

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# 12. REFERENCES
# ════════════════════════════════════════════════════════════════════════════
doc.add_heading("12. References", level=1)

refs = [
    "R Core Team (2024). R: A language and environment for statistical computing. R Foundation for Statistical Computing, Vienna, Austria. https://www.r-project.org/",
    "Wickham, H., François, R., Henry, L. & Müller, K. (2023). dplyr: A Grammar of Data Manipulation. R package version 1.1.x. https://dplyr.tidyverse.org/",
    "Wickham, H. (2016). ggplot2: Elegant Graphics for Data Analysis. Springer-Verlag New York. https://ggplot2.tidyverse.org/",
    "Wickham, H. & Bryan, J. (2023). readxl: Read Excel Files. R package. https://readxl.tidyverse.org/",
    "Spinu, V., Grolemund, G. & Wickham, H. (2023). lubridate: Make Dealing with Dates a Little Easier. R package. https://lubridate.tidyverse.org/",
    "Wickham, H. (2023). scales: Scale Functions for Visualization. R package. https://scales.r-lib.org/",
    "RStudio Desktop. Posit Software, PBC. https://posit.co/download/rstudio-desktop/",
    "CRAN – Comprehensive R Archive Network. https://cran.r-project.org/",
]
for i, ref in enumerate(refs, 1):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(f"[{i}] {ref}")
    r.font.name = FONT; r.font.size = Pt(12)

doc.add_page_break()

# ════════════════════════════════════════════════════════════════════════════
# APPENDIX: KEY R CODE
# ════════════════════════════════════════════════════════════════════════════
doc.add_heading("Appendix: Key R Code", level=1)
norm("The complete analysis script is saved as R_Scripts/superstore_analysis.R. The most important code segments are shown below.")
doc.add_paragraph()

code_blocks = [
    ("A. Package Setup and Loading",
     'packages <- c("readxl","dplyr","ggplot2","lubridate","tidyr","scales")\n'
     'new_packages <- packages[!packages %in% installed.packages()[,"Package"]]\n'
     'if (length(new_packages) > 0) install.packages(new_packages)\n'
     'library(readxl); library(dplyr); library(ggplot2)\n'
     'library(lubridate); library(tidyr); library(scales)'),
    ("B. Data Import",
     'orders  <- read_excel("Data/Superstore Dataset.xlsx", sheet = "Orders")\n'
     'returns <- read_excel("Data/Superstore Dataset.xlsx", sheet = "Returns")'),
    ("C. Data Cleaning",
     'names(orders)[1] <- "Row_ID"\n'
     'orders <- orders %>% mutate(\n'
     '  `Order Date` = as.Date(`Order Date`),\n'
     '  `Ship Date`  = as.Date(`Ship Date`),\n'
     '  Sales = as.numeric(Sales), Profit = as.numeric(Profit),\n'
     '  Category = as.factor(Category), Region = as.factor(Region))\n'
     'colSums(is.na(orders))   # Check missing values\n'
     'sum(duplicated(orders))  # Check duplicates'),
    ("D. Feature Engineering",
     'orders <- orders %>% mutate(\n'
     '  Order_Year  = year(`Order Date`),\n'
     '  Order_Month = month(`Order Date`, label = TRUE),\n'
     '  Year_Month  = floor_date(`Order Date`, unit = "month"))'),
    ("E. Descriptive Statistics",
     'sapply(orders[,c("Sales","Profit","Quantity")], mean,   na.rm=TRUE)\n'
     'sapply(orders[,c("Sales","Profit","Quantity")], median, na.rm=TRUE)\n'
     'sapply(orders[,c("Sales","Profit","Quantity")], sd,     na.rm=TRUE)\n'
     'sapply(orders[,c("Sales","Profit","Quantity")], var,    na.rm=TRUE)'),
    ("F. Grouped Analysis",
     'category_summary <- orders %>%\n'
     '  group_by(Category) %>%\n'
     '  summarise(Total_Sales  = sum(Sales,  na.rm=TRUE),\n'
     '            Total_Profit = sum(Profit, na.rm=TRUE),\n'
     '            Profit_Margin = Total_Profit/Total_Sales*100)'),
    ("G. Pearson Correlation",
     'cor(orders[,c("Sales","Profit","Quantity")],\n'
     '    use="complete.obs", method="pearson")'),
    ("H. Returns Matching Check",
     'matching_ids <- intersect(unique(orders$`Order ID`),\n'
     '                          unique(returns$`Order ID`))\n'
     'length(matching_ids)   # Result: 0'),
    ("I. Simple Linear Regression",
     'model <- lm(Profit ~ Sales, data = orders)\n'
     'summary(model)\n'
     '# Result: Profit = -25.86 + 0.244*Sales, R2=0.343, p<2.2e-16'),
]

for title, code in code_blocks:
    norm(title, bold=True)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.left_indent = Inches(0.3)
    r = p.add_run(code)
    r.font.name = "Courier New"; r.font.size = Pt(9)
    doc.add_paragraph()

# ── Save ──────────────────────────────────────────────────────────────────────
doc.save(OUT)
print(f"SUCCESS: Report saved to:\n{OUT}")
