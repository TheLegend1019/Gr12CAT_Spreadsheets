# Gr12CAT_Spreadsheets

Here’s a **complete GitHub-ready Markdown guide** for **Grade 12 NSC (CAPS) Computer Applications Technology — Spreadsheets**.
It’s structured exactly like a professional classroom resource and `README.md` file, fully CAPS-aligned, cleanly formatted for GitHub display.

---

# Grade 12 CAT — Spreadsheets (CAPS/NSC)

*A start-to-finish, classroom-ready handbook.*

---

## 📘 Table of Contents

1. [Overview](#overview)
2. [Software & Setup](#software--setup)
3. [Spreadsheet Interface](#spreadsheet-interface)
4. [Cell Referencing & Data Types](#cell-referencing--data-types)
5. [Formulas vs Functions](#formulas-vs-functions)
6. [Mathematical Functions](#mathematical-functions)
7. [Text Functions](#text-functions)
8. [Date & Time Functions](#date--time-functions)
9. [Logical Functions (IF, AND, OR, NOT)](#logical-functions-if-and-or-not)
10. [Lookup & Reference Functions (VLOOKUP/HLOOKUP)](#lookup--reference-functions-vlookup--hlookup)
11. [Counting & Statistical Functions](#counting--statistical-functions)
12. [Conditional Calculations (SUMIF/COUNTIF)](#conditional-calculations-sumifcountif)
13. [Data Validation & Protection](#data-validation--protection)
14. [Sorting, Filtering & Subtotals](#sorting-filtering--subtotals)
15. [Charts & Graphs](#charts--graphs)
16. [What-If Analysis (Goal Seek & Scenarios)](#what-if-analysis-goal-seek--scenarios)
17. [Importing & Linking Data](#importing--linking-data)
18. [Practical Tasks & Exercises](#practical-tasks--exercises)
19. [Common Errors & Fixes](#common-errors--fixes)
20. [CAPS Assessment Alignment](#caps-assessment-alignment)
21. [Submission Checklist](#submission-checklist)
22. [References & Further Reading](#references--further-reading)

---

## 🧾 Overview

Grade 12 Spreadsheets form a critical part of the **CAT Practical Paper 1**. Learners must be able to:

* Design, format, and calculate with accuracy and efficiency.
* Analyse data using **formulas**, **functions**, and **graphs**.
* Produce professional-quality business reports, invoices, and summaries.
* Solve real-world data problems using logic and analysis.

---

## 🖥️ Software & Setup

* **Microsoft Excel 2019 / 365** (official CAPS standard)
* **LibreOffice Calc** (acceptable open-source alternative)
* Save files in `.xlsx` or `.ods` formats.
* Enable *Formula Bar*, *Gridlines*, *Headings*, and *Sheet Tabs* for visibility.

---

## 🧩 Spreadsheet Interface

| Term            | Description                                                    |
| --------------- | -------------------------------------------------------------- |
| **Cell**        | The intersection of a row and column (e.g. B5).                |
| **Range**       | A selection of cells, e.g. A1:A10.                             |
| **Worksheet**   | A single page or tab within a workbook.                        |
| **Workbook**    | The entire spreadsheet file containing one or more worksheets. |
| **Formula Bar** | Displays or edits a formula in the active cell.                |

---

## 🔢 Cell Referencing & Data Types

| Reference Type | Example      | Description                  |
| -------------- | ------------ | ---------------------------- |
| **Relative**   | `=A1+B1`     | Changes when copied.         |
| **Absolute**   | `=$A$1+$B$1` | Does not change when copied. |
| **Mixed**      | `=$A1+B$1`   | Locks either row or column.  |

**Data Types:** Text, Number, Date/Time, Boolean (TRUE/FALSE).

---

## ⚙️ Formulas vs Functions

* **Formula:** User-created expression → `=B2*C2`.
* **Function:** Built-in command → `=SUM(B2:B10)`.

Always start with `=` sign.

---

## ➕ Mathematical Functions

| Function                  | Purpose       | Example            |
| ------------------------- | ------------- | ------------------ |
| `SUM(range)`              | Adds numbers  | `=SUM(B2:B10)`     |
| `AVERAGE(range)`          | Mean value    | `=AVERAGE(C2:C10)` |
| `MAX(range)`              | Highest value | `=MAX(D2:D20)`     |
| `MIN(range)`              | Lowest value  | `=MIN(D2:D20)`     |
| `ROUND(number, decimals)` | Rounds number | `=ROUND(A1, 2)`    |

---

## 🧠 Text Functions

| Function                           | Use                 | Example          |
| ---------------------------------- | ------------------- | ---------------- |
| `LEFT(text, num_chars)`            | Extracts from start | `=LEFT(A1, 3)`   |
| `RIGHT(text, num_chars)`           | Extracts from end   | `=RIGHT(A1, 4)`  |
| `MID(text, start, length)`         | Extracts middle     | `=MID(A1, 2, 5)` |
| `LEN(text)`                        | Length of text      | `=LEN(A1)`       |
| `CONCATENATE(text1, text2)` or `&` | Joins text          | `=A1 & " " & B1` |
| `UPPER/LOWER/PROPER`               | Case changes        | `=PROPER(A1)`    |

---

## 🗓️ Date & Time Functions

| Function                   | Purpose             | Example                 |
| -------------------------- | ------------------- | ----------------------- |
| `TODAY()`                  | Current date        | `=TODAY()`              |
| `NOW()`                    | Date & time         | `=NOW()`                |
| `DAY/MONTH/YEAR(date)`     | Extract parts       | `=YEAR(A1)`             |
| `DATEDIF(start, end, "y")` | Difference in years | `=DATEDIF(A1, B1, "y")` |

---

## 🧩 Logical Functions (IF, AND, OR, NOT)

| Function                                          | Description        | Example                    |
| ------------------------------------------------- | ------------------ | -------------------------- |
| `IF(logical_test, value_if_true, value_if_false)` | Conditional output | `=IF(B2>50,"Pass","Fail")` |
| `AND(condition1, condition2)`                     | Both must be true  | `=AND(B2>50,C2>50)`        |
| `OR(condition1, condition2)`                      | Either true        | `=OR(B2>50,C2>50)`         |
| `NOT(condition)`                                  | Reverses logic     | `=NOT(B2>50)`              |

Combine nested IFs for complex tests.

---

## 🔍 Lookup & Reference Functions (VLOOKUP / HLOOKUP)

| Function                                  | Description              | Example                              |
| ----------------------------------------- | ------------------------ | ------------------------------------ |
| `VLOOKUP(value, table, col_index, FALSE)` | Finds value vertically   | `=VLOOKUP(A2, $F$2:$H$20, 3, FALSE)` |
| `HLOOKUP(value, table, row_index, FALSE)` | Finds value horizontally | `=HLOOKUP(B1, A1:E3, 2, FALSE)`      |

> 💡 Always *absolute-reference* the lookup table (`$F$2:$H$20`).

---

## 📊 Counting & Statistical Functions

| Function            | Description            | Example               |
| ------------------- | ---------------------- | --------------------- |
| `COUNT(range)`      | Counts numbers         | `=COUNT(B2:B10)`      |
| `COUNTA(range)`     | Counts non-blank cells | `=COUNTA(A2:A10)`     |
| `COUNTBLANK(range)` | Counts empty cells     | `=COUNTBLANK(C2:C20)` |
| `MODE/ MEDIAN`      | Mode / Median          | `=MEDIAN(B2:B10)`     |

---

## 🎯 Conditional Calculations (SUMIF/COUNTIF)

| Function                            | Description           | Example                         |
| ----------------------------------- | --------------------- | ------------------------------- |
| `SUMIF(range, criteria, sum_range)` | Sum if criteria met   | `=SUMIF(B2:B10, ">50", C2:C10)` |
| `COUNTIF(range, criteria)`          | Count if criteria met | `=COUNTIF(B2:B10, "Pass")`      |

---

## 🔐 Data Validation & Protection

* **Restrict input:** Data → Validation → Whole number / List / Date.
* **Input messages & error alerts** help guide users.
* **Protect Sheets:** Review → Protect Sheet → Set password.
* **Lock formulas** to avoid overwriting.

---

## 🔽 Sorting, Filtering & Subtotals

* **Sort:** Arrange A→Z or Z→A by one or more fields.
* **Filter:** Show only matching records using criteria.
* **Subtotal:** Data → Subtotal → Select function (SUM/AVG).

> **Tip:** Use “Remove Duplicates” before final submission.

---

## 📈 Charts & Graphs

| Chart Type       | Use Case                        |
| ---------------- | ------------------------------- |
| **Column/Bar**   | Compare categories              |
| **Line**         | Trends over time                |
| **Pie**          | Proportions                     |
| **Scatter (XY)** | Relationships between variables |

**Guidelines:**

* Include **titles, axis labels, legends**.
* Avoid 3-D unless required.
* Use **chart filters** for dynamic displays.

---

## 🧮 What-If Analysis (Goal Seek & Scenarios)

* **Goal Seek:** *Data → What-If Analysis → Goal Seek*

  * Set cell → Target value → Change cell.
* **Scenario Manager:** Compare different input combinations (e.g. high/low sales).

---

## 🔗 Importing & Linking Data

* Import `.csv` / `.txt` files via **Data → From Text/CSV**.
* Use **external links** between sheets: `='Sales2024'!B2`.
* Use **Named Ranges** to make formulas clearer.

---

## 🧠 Practical Tasks & Exercises

1. **Invoice System:** IF + VLOOKUP + Formatting.
2. **Marks Register:** Conditional colour coding of results.
3. **Stock Tracker:** SUMIF + COUNTIF + Charts.
4. **Budget Planner:** Goal Seek + Absolute Referencing.
5. **Staff Schedule:** DATE + TEXT + Validation.

---

## ⚠️ Common Errors & Fixes

| Error Message | Cause                  | Fix                                  |
| ------------- | ---------------------- | ------------------------------------ |
| `#VALUE!`     | Wrong data type        | Check cell contents                  |
| `#DIV/0!`     | Division by zero       | IFERROR or check denominator         |
| `#NAME?`      | Function misspelled    | Verify syntax                        |
| `#REF!`       | Invalid cell reference | Re-link deleted cells                |
| `#N/A`        | Lookup failed          | Ensure match exists or use `IFERROR` |

---

## 🧩 CAPS Assessment Alignment

| Skill Area                    | % Weight | Example Task                      |
| ----------------------------- | -------- | --------------------------------- |
| **Calculations & Functions**  | 40 %     | Nested IFs, Lookups               |
| **Data Management**           | 20 %     | Sorting, Filtering, Validation    |
| **Analysis & Charts**         | 25 %     | Graphs + Trends                   |
| **Formatting & Presentation** | 15 %     | Cell styles, Headers, Print setup |

---

## ✅ Submission Checklist

* [ ] All formulas visible (show formulas Ctrl + `).
* [ ] Headings & labels clear and consistent.
* [ ] All sheets named and organised.
* [ ] Charts labelled and titled.
* [ ] Proofread for spelling & typos.
* [ ] Printed in **landscape** with **gridlines**.
* [ ] File name format: `Name_Surname_Spreadsheet12.xlsx`.

---

## 📚 References & Further Reading

* **CAPS Document (CAT Grades 10-12)** – DBE, 2011.
* **CAT Exam Guideline 2023** – Department of Basic Education.
* **Excel Help & Training:** [support.microsoft.com/excel](https://support.microsoft.com/excel)
* **Spreadsheet Practice Sites:** [gcflearnfree.org/excel](https://edu.gcfglobal.org/en/excel/)
* **LibreOffice Calc Guide:** [documentation.libreoffice.org](https://documentation.libreoffice.org)

---

### ✨ Author Notes

This repository is designed for **Grade 12 CAT educators and learners** preparing for the NSC Practical Exam.
Fork this repo to add tasks, sample data files, and CAPS-aligned worksheets.

---
