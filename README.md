# Myntra Apparel Data Analysis (Excel Case Study)

## 📌 Project Overview
An end-to-end data cleaning, analysis, and dynamic lookup project performed on a dataset of 20,000+ Myntra fashion apparel items using Microsoft Excel. The objective was to transform messy e-commerce data into a structured, reliable format and build an interactive search tool to support pricing, discounting, and inventory decisions.

* **Dataset:** [Myntra Apparel Dataset](https://drive.google.com/file/d/1CDaWFvkccjdUw1E_gipTKOfMqiHNhNQL/view)
* **Tools Used:** Microsoft Excel (Dynamic Arrays, Excel Tables, Data Validation, Advanced Lookup Functions)
* **Deliverables:** Cleaned Excel Workbook (`.xlsx`) & Executive Presentation (`.pdf`)

---

## 🛠️ Methodology & Key Formulas

### A. Data Cleaning & Preparation
* **Deduplication:** Audited the raw dataset using `=UNIQUE(Sheet1!A:M)` to ensure 100% unique records without modifying raw data.
* **Discount Standardization:** Used nested `SUBSTITUTE` functions (`=SUBSTITUTE(SUBSTITUTE(M2,"OFF", ""),", Hurry*", "")`) to strip irregular text and converted percentage offers into uniform flat rupee values via multiplication.
* **Intelligent Imputation:** Filled missing `DiscountPrice` values (where both price and offer were null) using category-wise averages via `AVERAGEIFS`, capped by `MIN` so imputed prices never exceed original prices.
* **Handling Null Sizes:** Replaced blank entries in `SizeOption` with `"Not Available."` using `ISBLANK`.

### B. Data Analysis & Categorization
* **Top-Rated Pricing:** Calculated the average original price for products rated above 4 using `AVERAGEIFS`.
* **Deep Discount Volume:** Counted products offering >50% OFF using `=COUNTIF(L:L, ">50%")`.
* **Core Size Availability:** Tracked items available in size `"M"` (including multi-size strings) using wildcards: `=COUNTIF(O:O, "*M*")`.
* **Dynamic Segmentation:** Converted the dataset into an official Excel Table and categorized items using structured references:
  `=IF([@[DISCOUNT OFFER ( IN %)]]>50%, "High Discount", "Low Discount")`

### C. Dynamic Data Retrieval & Interface
* **Multi-Attribute Lookup:** Retrieved Brand Name, Discount Price, and Rating for Product ID `11226634` using `XLOOKUP`.
* **Flexible Lookup:** Pulled the Discount Price for Product ID `6744434` using `=INDEX(I:I, MATCH(6744434, B:B, 0), 0)`.
* **Interactive Two-Way Search Tool:** Combined **Data Validation** dropdown lists (for Product IDs and Table Headers) with a **nested `XLOOKUP`**:
  `=XLOOKUP(W31, B2:B20001, XLOOKUP(W33, Table2[#Headers], A2:S20001))`

---

## 📂 Repository Files
* `Myntra_Apparel_Analysis.xlsx` — Complete workbook with raw data, cleaned tables, and the interactive search tool.https://docs.google.com/spreadsheets/d/1C7n5cjNCf3PCy6GaC0jTz0S9tW_LLM0T/edit?usp=drivesdk&ouid=105712810664005448449&rtpof=true&sd=true
* `Myntra_Apparel_Presentation.pdf` — Full 15-slide breakdown of business context, formulas, and results.https://drive.google.com/file/d/1TjbNOirHgN0L2l6AnGLMxDyv3mC2ulx6/view?usp=drivesdk

---

## 💡 Key Takeaways
* Formula-driven cleaning keeps workflows dynamic and auditable compared to one-off manual edits.
* Pairing Data Validation with nested `XLOOKUP` turns a static spreadsheet into a user-friendly retrieval tool for non-technical stakeholders.
