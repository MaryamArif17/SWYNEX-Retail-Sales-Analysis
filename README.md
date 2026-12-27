# 📊 Retail Sales & Profitability Analysis

### SWYNEX Tech | Data Analyst Internship | Task 02

---

## 📌 Project Overview

This project focuses on analysing retail sales data to evaluate business performance, profitability, and product returns.

Using Python and Pandas, I developed an analytical workflow to calculate key performance indicators (KPIs), examine monthly and regional sales trends, compare product category profitability, and generate structured Excel reports.

The project also incorporates data validation, testing, and financial reconciliation to improve the reliability and accuracy of the analysis.

## 🎯 Project Objectives

- Calculate net sales, total cost, and gross profit.
- Analyse monthly sales and profitability trends.
- Compare performance across different regions.
- Evaluate category-wise sales and gross margins.
- Calculate transaction return rates.
- Validate input data and test invalid scenarios.
- Generate structured Excel reports.
- Reconcile grouped results with overall financial totals.

## 🛠️ Tools & Technologies

| Technology | Purpose |
|---|---|
| Python | Data analysis and automation |
| Pandas | Data manipulation and aggregation |
| OpenPyXL | Excel workbook generation |
| Microsoft Excel | Reporting and analysis |
| VS Code | Development environment |

## 📁 Project Structure

```text
SWYNEX-Retail-Sales-Analysis/
│
├── inputs/
│   ├── analysis-template.xlsx
│   ├── cleaned_transactions.csv
│   ├── data-dictionary.csv
│   ├── retail-sales-raw.csv
│   └── validation-template.csv
│
├── outputs/
│   ├── sales_analysis.xlsx
│   ├── validation_results.csv
│   ├── reconciliation_results.csv
│   └── findings.txt
│
├── screenshots/
│   ├── KPI-Summary.png
│   ├── Monthly-Summary.png
│   └── Category-Summary.png
│
├── main.py
├── README.md
└── .gitignore
```

## ⚙️ Analysis Workflow

The project follows a structured analytical workflow:

**1. Data Loading**

- Imported the cleaned transaction dataset using Pandas.
- Checked the required columns and data types.

**2. Data Validation**

- Checked for missing and invalid values.
- Validated dates and numerical fields.
- Checked quantity, price, cost, and return constraints.

**3. KPI Calculation**

Calculated sales, cost, gross profit, gross margin, and return rate.

**4. Performance Analysis**

Grouped the data to evaluate performance by:

- Month
- Region
- Product category

**5. Reporting**

Generated an Excel workbook containing overall KPIs and separate monthly, regional, and category summaries.

**6. Validation & Reconciliation**

Tested normal, empty, and invalid inputs and reconciled grouped financial totals against overall results.

## 📐 Key Performance Indicators

| KPI | Calculation |
|---|---|
| Net Sales | Quantity × Unit Price |
| Total Cost | Quantity × Unit Cost |
| Gross Profit | Net Sales − Total Cost |
| Gross Margin | (Gross Profit / Net Sales) × 100 |
| Return Rate | (Returned Transactions / Total Valid Transactions) × 100 |

*Returned transactions are excluded from net sales and cost calculations but included in the return-rate calculation.*

## 📈 Key Results

| Metric | Result |
|---|---:|
| Valid Transactions | 483 |
| Returned Transactions | 39 |
| Net Sales | 699,180.00 |
| Total Cost | 454,517.12 |
| Gross Profit | 244,662.88 |
| Gross Margin | 34.99% |
| Return Rate | 8.07% |

## 🔍 Key Business Insights

**1. Category Profitability**

Home recorded the highest gross margin at approximately **36.02%**, while Office had the lowest at approximately **33.91%**.

**2. Monthly Sales Performance**

March recorded the highest monthly net sales, reaching **150,400.00**.

**3. Return Rate Trends**

May recorded the lowest return rate at approximately **3.96%**, while February had the highest at approximately **11.70%**.

**4. Regional Performance**

West generated the highest regional net sales, amounting to **195,320.00**.

These findings demonstrate how profitability and return metrics can reveal differences in performance across product categories, regions, and time periods.

## 📊 Analysis Results

The generated Excel workbook contains the following worksheets:

- **Template:** Combined monthly, regional, and category results.
- **KPI Summary:** Overall business performance metrics.
- **Monthly Summary:** Sales, profit, margins, and return rates by month.
- **Regional Summary:** Regional performance comparison.
- **Category Summary:** Category-wise profitability and returns.

## 📸 Project Screenshots

### 1. KPI Summary

![KPI Summary](screenshots/KPI-Summary.png)

### 2. Monthly Sales Analysis

![Monthly Summary](screenshots/Monthly-Summary.png)

### 3. Category Performance

![Category Summary](screenshots/Category-Summary.png)

## 🧪 Validation & Testing

Three validation scenarios were performed using the project's validation function.

| Test ID | Test Scenario | Result |
|---|---|---|
| T01 | Normal cleaned input | ✅ PASS |
| T02 | Empty input | ✅ PASS |
| T03 | Negative quantity | ✅ PASS |

### Financial Reconciliation

- Sales reconciliation: ✅ PASS
- Gross profit reconciliation: ✅ PASS

The grouped sales and gross profit totals matched the corresponding overall totals.

## 📦 Project Deliverables

| File | Description |
|---|---|
| `main.py` | Main Python analysis program |
| `sales_analysis.xlsx` | Generated Excel analysis workbook |
| `validation_results.csv` | Input validation test results |
| `reconciliation_results.csv` | Financial reconciliation results |
| `findings.txt` | Summary of business findings |

## 🚀 How to Run the Project

### Prerequisites

- Python 3.13 or later
- Pandas
- OpenPyXL

### 1. Clone the Repository

```bash
git clone https://github.com/MaryamArif17/SWYNEX-Retail-Sales-Analysis.git
```

### 2. Navigate to the Project Folder

```bash
cd SWYNEX-Retail-Sales-Analysis
```

### 3. Install Dependencies

```bash
pip install pandas openpyxl
```

### 4. Run the Analysis

```bash
python main.py
```

The generated reports will be saved in the `outputs/` directory.

## 📝 Assumptions & Limitations

- The dataset is fictional and intended for analytical learning purposes.
- Returned transactions are excluded from sales and cost calculations.
- Gross profit represents net sales less product cost; operating expenses, taxes, and other overheads are not included.
- The analysis relies on the accuracy of the cleaned dataset produced in Task 01.
- The normal-input validation includes expected financial totals for this particular dataset.

## 🎓 Conclusion

This project demonstrates a Python-based retail analytics workflow, combining data validation, KPI calculations, profitability analysis, automated Excel reporting, and financial reconciliation.

It provided practical experience in transforming transaction-level data into structured reports and meaningful business insights.

---

**Project:** SWYNEX Tech Data Analyst Internship — Task 02  
**Domain:** Retail Sales & Profitability Analytics  
**Technologies:** Python | Pandas | OpenPyXL | Excel
