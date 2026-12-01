# Retail Location Dataset Cleaning (San Francisco Bay Area)

## Project Overview
This project demonstrates end-to-end data cleaning, validation, and standardization of a raw retail location dataset containing Boba Tea shop records across the San Francisco Bay Area (Fremont, Newark, and Union City, California) using **Microsoft Excel**.

## Dataset Structure
The workbook (`San-Francisco-Boba-Tea-Shop-Location-Info.xlsx`) is organized into three tabs:
* **`San-Francisco-Boba-Tea-Shop-Loc` (Raw Data):** Unedited original records preserved for auditability and reference.
* **`Clean_Data`:** Final standardized dataset ready for spatial mapping and reporting.
* **`Changelog`:** Step-by-step log documenting every data issue identified and the exact transformation applied.

## Key Data Cleaning & Transformation Steps
1. **Data Preservation:** Duplicated the raw dataset into a separate working sheet (`Clean_Data`) to keep original records intact.
2. **Coordinate Parsing (`lat-long` Split):** Separated combined text coordinates (e.g., `37.56295-122.01004`) into distinct numeric `Latitude` and `Longitude` columns using **Find & Replace** (`-12` → `|-12`) and **Text to Columns** (`|` delimiter), preserving negative Western Hemisphere longitude signs.
3. **Duplicate & Invalid Record Removal:** Identified and removed exact duplicate entries (such as `id` 17 and `id` 21) using **Remove Duplicates**, and eliminated conflicting duplicate records (`id` 6 with an invalid `6.7` rating vs. valid `4.0`).
4. **Out-of-Range Rating Validation:** Standardized ratings exceeding the valid 1–5 scale (e.g., `5.2`) using `=IF(C2>5, 5, C2)` to maintain consistent scoring.
5. **Text Standardization (`name`):** Removed hyphens, trimmed extra spaces, and converted store names to consistent Title Case using `=TRIM(PROPER(SUBSTITUTE(..., "-", " ")))` alongside `VLOOKUP` verification.

## Tools & Functions Used
* **Microsoft Excel:** Text to Columns, Find & Replace, Remove Duplicates, Paste Values
* **Formulas:** `IF()`, `VLOOKUP()`, `TRIM()`, `PROPER()`, `SUBSTITUTE()`
