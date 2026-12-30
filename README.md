# 📊 Fundamental Booster | Excel Analytics Project

**Microsoft Excel · Formula-driven analysis · Education, Sales & HR**

## 🎯 Project overview

This foundational Excel project demonstrates how spreadsheet formulas turn structured records into useful information. It covers student performance, sales transactions and employee information through logical calculations, lookup functions, conditional aggregation and dynamic references.

## 📁 Project at a glance

| Worksheet | Records | Formula cells |
|---|---:|---:|
| Students Grade | 20 | 249 |
| Sales Data | 20 | 187 |
| Employee Data | 20 | 102 |
| **Total** | **60** | **538** |

The reviewed workbook contains no saved Excel error cells. This is a saved-file check, not an independent live recalculation or a guarantee of formula correctness.

## 🔄 Analytical workflow

```mermaid
flowchart TD
    A[Source datasets] --> B[Review fields and data types]
    B --> C[Apply Excel formulas]
    C --> D[Students: grades and scores]
    C --> E[Sales: discounts and net amounts]
    C --> F[Employees: service and lookups]
    D --> G[Conditional summaries and dynamic retrieval]
    E --> G
    F --> G
    G --> H[Review results and formula errors]
    H --> I[Document findings and limitations]
```

## 🧮 Excel skills demonstrated

| Skill | Application |
|---|---|
| Relative and absolute references | Score percentage using a fixed maximum marks cell |
| IF, nested IF, AND, OR | Grades, sales performance and eligibility |
| COUNTIFS, SUMIFS, AVERAGEIFS | Conditional counts, totals and averages |
| VLOOKUP, XLOOKUP | Student names, transaction amounts and employee salaries |
| INDEX, MATCH, XMATCH | Multi-criteria retrieval and dynamic field selection |
| FILTER | Students with average marks above 80 |
| INDIRECT, OFFSET | Dynamic range totals and variable-length totals |
| TODAY, DATEDIF, YEAR, MONTH, TEXT | Enrollment and employment date analysis |
| LEFT, FIND, UPPER, LOWER | Text extraction and standardization |
| ROUND, CEILING, FLOOR | Numeric rounding |
| IFERROR | Handling missing lookup results |

## 📸 Project screenshots

<!-- Add actual Excel screenshots to the screenshots folder before publishing. The following relative image paths are ready for GitHub. -->

### 1. Student performance analysis

![Students Grade worksheet](screenshots/STUDENT1.png)
(screenshots/STUDENT2.png)

Calculates total marks, averages, grades and score percentages, with a dynamic top-student list.

### 2. Sales analysis

![Sales Data worksheet](screenshots/SALE1.png)
(screenshots/SALE2.png)

Calculates transaction performance, discounts and net amounts, with region and product-based summaries.

### 3. Employee analysis

![Employee Data worksheet](screenshots/EMPLOYEE.png)

Retrieves employee details and salaries and calculates service duration.

## 💡 Selected results

The following values are from the reviewed workbook's saved calculation results, not from an external business dataset.

- **Students:** 2 students have average marks above 80; 19 have mathematics marks above 60.
- **Sales:** total recorded transaction amount is 507,725; South-region Keyboard sales total 42,233.
- **HR:** the example Employee 2 salary lookup returns 31,943 and the department lookup returns Finance.

## 🔍 Formula examples

**Student grade (Students Grade, H2)**

```excel
=IF(G2>=80,"A",IF(G2>=60,"B",IF(G2>=40,"C","Fail")))
```

**Conditional sales total (Sales Data, R9)**

```excel
=SUMIFS(E2:E21,C2:C21,R2,B2:B21,R3)
```

**Employee service duration (Employee Data, G20)**

```excel
=IF(E20>TODAY(),0,DATEDIF(E20,TODAY(),"Y"))
```

## ⚠️ Limitations and next improvements

- This is a small educational dataset, not a production analytics system or customer churn dashboard.
- Product lookup returns a transaction amount, not a unit price. Repeated product or employee names can make first-match lookups ambiguous.
- Discount eligibility and discount rates are currently calculated separately; confirm whether eligibility should control discounts before changing the rule.
- Standardize service-duration formulas across employees and handle future joining dates in both years and days calculations.
- Add input validation, test missing lookup keys, and verify dynamic array outputs in desktop Excel.
- Use Excel Tables and add concise business summaries as a future enhancement.

## 📂 Repository structure

```text
Fundamental-Booster-Excel/
├── README.md
├── Fundamental_Booster.xlsx
└── screenshots/
    ├── students-grade.png
    ├── sales-data.png
    └── employee-data.png
```

## 🚀 How to use

1. Download `Fundamental_Booster.xlsx` from this repository.
2. Open it in Microsoft Excel 365 or Excel 2021 or newer.
3. Explore the three worksheets and select formula cells to inspect their logic.
4. Change lookup inputs to test dynamic results.
5. Recalculate using Ctrl + Alt + F9.

## 👨‍💻 About the project

**Dev Gajdhar** — BTech student in AI & Machine Learning, developing practical skills in Excel and data analytics.

This project is intended to demonstrate foundational spreadsheet analysis, formula interpretation and structured problem-solving. Before publishing, ensure the dataset is permitted for public sharing and that all formulas can be explained independently in an interview.
