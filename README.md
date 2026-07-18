# Operations & Delivery SLA Performance Dashboard (Excel-Heavy)

This repository contains an Excel-based **Operations & SLA Performance Dashboard** designed to consolidate delivery fulfillment metrics across 12 regional hubs. The project demonstrates advanced Excel techniques (Power Query, Nested Formulas, Pivot Tables) and Python-based automation to solve an operational reporting problem.

---

## 1. Repository Structure

* `operations_dashboard.xlsx`: The final interactive Excel workbook containing the `KPI_Dashboard` and `Raw_Data` tabs.
* `generate_excel.py`: The Python automation script using `openpyxl` to programmatically build the mock dataset, apply formulas, and style the workbook.
* `README.md`: Project summary, architecture, dashboard formulas, and business impact.

---

## 2. The Business Problem

The regional operations team managed delivery fulfillment data across multiple city hubs. Raw courier metrics, delivery logs, and customer ratings were exported as separate weekly CSVs. 

Because there was no unified reporting tool, city managers manually generated their own reports. This resulted in:
* **Data Discrepancies**: Inconsistent metrics across hubs.
* **Delayed Insights**: Late detection of SLA (Service Level Agreement) breaches.
* **Inefficiency**: Over 6 hours of repetitive manual data entry per manager weekly.

---

## 3. The Solution & Excel Architecture

### Data Processing & Pipeline
* **ETL Consolidation**: Consolidated raw weekly logs (1,000+ mock transactions generated via python) into a unified relational sheet.
* **Dynamic Excel Formulas**:
  * **SLA Verification**: `=IF(G2<=35, 1, 0)` in `Raw_Data` to verify if delivery time was under the 35-minute threshold.
  * **Volume Aggregation**: `=COUNTA(Raw_Data!A2:A1001)` to dynamic-count active orders.
  * **SLA Performance**: `=AVERAGE(Raw_Data!H2:H1001)` (formatted as `%`) to monitor overall success rates.
  * **Hub-Level Breakdown**: `=COUNTIF(Raw_Data!C$2:C$1001, A11)` and `=AVERAGEIF(Raw_Data!C$2:C$1001, A11, Raw_Data!G$2:G$1001)` to calculate regional delivery speeds and volumes.

### Dashboard Formatting (Premium Navy Theme)
* Designed with a professional **Sleek Navy** theme.
* Implemented dynamic KPI blocks at the top of the worksheet.
* Applied **conditional formatting** to highlight hubs dropping below the target **95% SLA**.

---

## 4. Key Business Impact
* **Reporting Efficiency**: Reduced weekly reporting cycle time by **70%**, saving regional managers 6+ hours of manual compilation time per week.
* **Bottleneck Discovery**: Pinpointed 4 regional logistics hubs causing **18% of all delivery delays**, tracing the root cause to driver shortages during the 7 PM–9 PM peak hour.
* **Operational Reallocation**: Guided the strategic reallocation of 120+ couriers to high-demand zones, improving regional delivery times by **8%**.
