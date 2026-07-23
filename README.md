Data Cleaning Project: Retail Orders → Analysis-Ready (Excel Only)
Overview

This project cleans a raw, messy retail orders dataset using Excel only — no code. It's my third data cleaning project, built specifically to prove the same cleaning logic used in Python (pandas) can be done natively in Excel using formulas and built-in tools.

The Problem

The raw dataset (messy_retail_data.xlsx, 163 rows) contained:

Missing values across 4 columns (Category, OrderDate, Quantity, Price)
13 duplicate rows — some exact, some only visible after standardizing text formatting
Inconsistent category text (case differences, spelling variants like Stationary vs Stationery, Foot Wear vs Footwear)
Order dates written in multiple formats (2024-03-15, 15/03/2024, 03/15/2024, 25-Mar-2024, March 13, 2024)
Approach
Explored the data manually — froze the header row, applied filters, and used COUNTBLANK to quantify missing values per column before touching anything.
Handled missing values using Go To Special → Blanks combined with Ctrl+Enter to bulk-fill values: numeric fields (Quantity, Price) filled with MEDIAN(), Category filled with "Unknown", and rows missing OrderDate were filtered and deleted since date-based analysis requires a valid date.
Removed exact duplicates using Excel's built-in Remove Duplicates tool.
Standardized text using TRIM() and PROPER() for CustomerName and Category. Where simple case-fixing wasn't enough (genuine spelling/spacing variants), built a VLOOKUP-based mapping table to correct each variant to one canonical category.
Re-ran duplicate detection after text standardization — this surfaced an additional hidden duplicate that only matched once names were in a consistent format.
Attempted full date standardization using nested formulas (DATEVALUE, DATE, MATCH against a month-name array) to handle all five date formats. Most rows converted successfully; a subset with month-name formats (e.g. March 13, 2024) resisted full automation due to regional date-parsing behavior in Excel — documented below as a known limitation rather than forced into an unreliable fix.
Documented before/after impact in a summary table and chart, built directly in Excel.
Results
Metric	Before	After
Total Rows	163	144
Missing Values	38	0
Duplicate Rows	13	0
Unique Categories	12	7
Known Limitation

Roughly 20% of rows using a "Month Day, Year" text date format (e.g. March 13, 2024) could not be fully converted to real Excel dates through formulas alone, due to inconsistencies in how Excel parses month names against regional settings. Rather than force an unreliable automated fix, these rows were left as identifiable text for manual review — a deliberate, documented trade-off rather than a hidden gap.

Tools Used
Microsoft Excel — formulas (COUNTBLANK, MEDIAN, TRIM, PROPER, VLOOKUP, DATE, DATEVALUE, MATCH), Go To Special, Remove Duplicates, Filters, native charting
Files in This Repo
File	Description
messy_retail_data.xlsx	Original raw dataset
cleaned_retail_data.xlsx	Final cleaned dataset, including before/after summary sheet and chart
Key Takeaway

The same data cleaning logic used in pandas — median imputation, mapping messy categories to clean ones, deduplication in two passes — can be done entirely with Excel formulas and built-in tools. Not every edge case has to be forced into automation; knowing when to document a limitation instead of chasing an unreliable fix is itself part of good data cleaning practice.
