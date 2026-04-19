# 🧹 Product Dataset — Data Cleaning Project

**Tool:** Microsoft Excel
**Dataset:** 3,847 raw product records
**Deliverable:** Clean, SEO-optimised dataset of 3,541 unique products

---

## 📌 Project Overview

This project involved a full data cleaning and preparation exercise on a raw product dataset containing 3,847 records across 6 columns — covering product identifiers, titles, marketing copy, category codes, and physical dimensions.

The objective was to bring the dataset up to the quality standard required for reliable marketing analysis, SEO optimisation, and downstream tool integration.

---

## 📊 Key Results

| Metric | Before | After |
|--------|--------|-------|
| Total Rows | 3,847 | 3,541 |
| Duplicate Records | 306 | 0 |
| Missing bullet_points | 41.4% | 0% |
| Missing description | 55.7% | 0% |
| Titles within SEO target (≤50 chars) | 26.6% | 100% |
| Total Columns | 6 | 7 (+short_title) |

---

## 🛠️ Data Cleaning Steps

### 1. Column Standardisation
All 6 column names were inconsistently formatted — some all-caps, some mixed case. Every column was renamed using **snake_case** convention to ensure clean loading into Python, SQL, and BI platforms.

### 2. Duplicate Removal
Using `product_id` as the unique key, **306 duplicate records** were identified and removed using Excel's built-in Remove Duplicates function — reducing the dataset from 3,847 to 3,541 rows (8% reduction).

### 3. Missing Value Treatment
Rather than deleting rows with missing data, a targeted imputation strategy was applied:
- **Text columns** (bullet_points, description) → Filled with descriptive placeholder text using IF formula
- **Numeric columns** (product_type_id, product_length) → Filled with column mean using AVERAGE()

### 4. Format Standardisation
- product_length values rounded to 2 decimal places
- Validated zero negative values in both numeric columns using COUNTIF

### 5. SEO Title Engineering — short_title Feature
**Problem:** 73.4% of product titles (2,823 out of 3,847) exceeded 50 characters — too long for SEO meta tags and ad headlines.

**Solution:** Created a new `short_title` column using a 4-step process:
1. **Special character cleaning** — Used Find & Replace (Ctrl+H) to fix corrupted UTF-8 sequences (e.g. â€™ → ', â€œ → ")
2. **Formula truncation** — Applied `=TRIM(LEFT(B2,50))` to cut titles to 50 characters
3. **Manual review** — Corrected mid-word cuts and rewrote titles that were poor SEO quality after truncation
4. **Final TRIM pass** — Applied `=TRIM(G2)` to remove extra spaces, then pasted as static values

**Result:** 98.5% of titles moved within the 50-character SEO target — up from 26.6%

---

## 🧰 Excel Formulas & Tools Used

| Purpose | Formula / Tool |
|---------|---------------|
| Count missing values | `=COUNTBLANK(C2:C3848)` |
| Fill missing text | `=IF(C2="","Placeholder",C2)` |
| Fill missing numeric | `=IF(E2="",AVERAGE($E$2:$E$3848),E2)` |
| Check negative values | `=COUNTIF(F2:F3848,"<0")` |
| Round to 2 decimals | `=ROUND(F2,2)` |
| Replace corrupted characters | `Ctrl + H` (Find & Replace) |
| Truncate title to 50 chars | `=TRIM(LEFT(B2,50))` |
| Remove extra spaces (final pass) | `=TRIM(G2)` |
| Paste as static values | `Ctrl + Alt + V > Values` |
| Check title length | `=LEN(G2)` |
| Remove duplicates | `Data > Remove Duplicates` |

---

## 🔍 Issues Found & Resolved

| Issue | Records Affected | Resolution |
|-------|-----------------|------------|
| Duplicate product_id | 306 rows | Removed via Remove Duplicates |
| Missing bullet_points | 1,591 (41.4%) | Filled with placeholder text |
| Missing description | 2,144 (55.7%) | Filled with placeholder text |
| Missing product_type_id | 178 (4.6%) | Replaced with column mean |
| Missing product_length | 178 (4.6%) | Replaced with column mean |
| Corrupted special characters | Multiple | Find & Replace for each sequence |
| Inconsistent column names | 6 columns | Renamed to snake_case |
| Titles too long for SEO | 2,823 (73.4%) | TRIM(LEFT) + manual correction |
| Mid-word cuts after truncation | Multiple rows | Manually corrected |
| Extra spaces after manual edits | All rows | Final TRIM pass |

---

## 💡 Recommendations

1. **short_title is production-ready** for SEO meta tags, ad copy generation, and product feed optimisation tools
2. **Save the Find & Replace character-cleaning list** as a reference — encoding issues will likely recur from the same data source
3. **Auto-generate descriptions** from bullet_points for products that have bullet points but no description — as a secondary data enrichment step
4. **Add an imputation flag column** to mark rows where product_type_id was imputed — so they can be tracked separately in segmentation
5. **Schedule periodic deduplication** runs whenever the dataset is refreshed — duplicate ProductIDs may re-enter through data pipeline updates
6. **Build a reusable Excel cleaning template** that pre-loads the Find & Replace sequence list and standard formulas for future dataset refreshes

---

## 📁 Files in This Repository

| File | Description |
|------|-------------|
| `Product_Dataset.xlsx` | Raw dataset — 3,847 records before cleaning |
| `Product_Dataset_Clean.xlsx` | Clean dataset — 3,541 records after cleaning |
| `Data_Cleaning_Report.pdf` | Full data cleaning report with methodology |

---

## 👩‍💻 Author

**Odunola Eunice Adams**
Data Analyst | Excel · Power BI · SQL
📧 dataanalystodunola@gmail.com
🌐 odunolaeunice.github.io
💼 linkedin.com/in/odunolaeuniceadams
