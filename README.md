# Manufacturing Line Productivity and Operational Efficiency Analysis

## Project Overview

This project evaluates manufacturing line productivity,
production downtime and operational efficiency using
Python and Power BI.

It was completed as part of the AnalystLab Africa
Week 8 Data Analytics Internship, Batch F.

**Author:** Praise Akubue-Williams

**Analysis period:** 29 August – 3 September 2024

## Business Problem

Manufacturing delays increase production duration
and reduce operational efficiency.

This project investigates the major sources of downtime,
compares operator and product performance, and identifies
opportunities for operational improvement.

## Project Objectives

- Measure actual production time against standard batch time.
- Calculate overall production efficiency.
- Identify leading downtime factors.
- Evaluate operator workload and performance.
- Investigate product-level production delays.
- Develop practical operational recommendations.
- Build an interactive Power BI dashboard.

## Dataset Overview

The source workbook contains four tables:

| Table | Records |
|---|---:|
| Line Productivity | 38 |
| Products | 6 |
| Downtime Factors | 12 |
| Line Downtime | 38 |

The analysis covers 38 production batches, four operators,
six products and 12 downtime factors.

## Tools and Technologies

- Python
- Pandas
- NumPy
- Jupyter Notebook
- Microsoft Excel
- Power BI
- Power Query
- DAX

## Data Preparation

The data preparation process included:

- Reviewing the supplied data dictionary.
- Inspecting missing values and duplicate records.
- Validating primary keys and relationships.
- Transforming wide downtime data into long format.
- Correcting midnight-crossing production timestamps.
- Calculating actual, standard and excess production time.
- Reconciling recorded downtime with excess production time.
- Preparing fact and dimension tables for Power BI.

Blank downtime values were treated as no recorded
downtime, while preserving their original missing-value
indicators.

## Key Performance Indicators

| KPI | Result |
|---|---:|
| Total Batches | 38 |
| Total Actual Production Time | 3,858 minutes |
| Total Standard Production Time | 2,470 minutes |
| Total Recorded Downtime | 1,388 minutes |
| Overall Production Efficiency | 64.02% |
| Average Batch Duration | 101.53 minutes |
| Average Excess Time | 36.53 minutes |
| Batches with Recorded Downtime | 35 |
| Substantially Delayed Batches | 21 |
| Operator-Related Downtime | 776 minutes |
| Operator-Related Downtime Share | 55.91% |

Production efficiency was calculated as total standard
production time divided by total actual production time,
multiplied by 100.

## Key Findings

### Production Performance

- Overall production efficiency was 64.02%.
- Recorded downtime accounted for 35.98% of actual production time.
- 21 batches exceeded their standard production time by at least 50%.
- These batches contributed 79.61% of total recorded downtime.
- Recorded downtime reconciled exactly with excess production time.

### Downtime Analysis

| Leading Factor | Minutes | Contribution |
|---|---:|---:|
| Machine Adjustment | 332 | 23.92% |
| Machine Failure | 254 | 18.30% |
| Inventory Shortage | 225 | 16.21% |
| Batch Change | 160 | 11.53% |
| Batch Coding Error | 145 | 10.45% |

The three leading downtime factors accounted for 58.43%
of total recorded downtime.

### Operator Performance

Observed operator efficiency ranged from 60.94% to 66.84%.

Machine adjustment was a recurring operator-related
downtime category.

Operator comparisons considered differences in workload,
product mix and production conditions.

### Product Performance

- LE-600 recorded the highest efficiency at 68.05%.
- CO-600 contributed 494 minutes of downtime and represented
  39.47% of production volume.
- OR-600 recorded 44.44% efficiency but was represented
  by only one batch.

## Interactive Power BI Dashboard

The dashboard consists of four interactive pages.

### 1. Production Overview

![Production Overview](screenshots/01_Production_Overview.png)

### 2. Downtime Analysis

![Downtime Analysis](screenshots/02_Downtime_Analysis.png)

### 3. Operator Performance

![Operator Performance](screenshots/03_Operator_Performance.png)

### 4. Product Performance

![Product Performance](screenshots/04_Product_Performance.png)

The dashboard includes synchronised date, product and
operator slicers, KPI cards, interactive visualisations
and page navigation.

## Operational Recommendations

1. Standardise machine adjustment and setup procedures.
2. Strengthen preventive maintenance programmes.
3. Introduce pre-production inventory availability checks.
4. Improve batch changeover procedures.
5. Introduce batch coding verification checks.
6. Provide targeted operator training and support.
7. Collect additional production data for continuous monitoring.

## Illustrative Improvement Scenarios

| Downtime Reduction | Minutes Saved | Estimated Efficiency |
|---|---:|---:|
| Baseline | 0 | 64.02% |
| 10% | 138.8 | 66.41% |
| 20% | 277.6 | 68.99% |
| 30% | 416.4 | 71.77% |

These scenarios assume unchanged production volume and
standard production time. They are illustrative
calculations rather than forecasts.

## Testing and Validation

| Validation Stage | Checks Passed |
|---|---:|
| Referential Integrity | 5/5 |
| Downtime Transformation | 10/10 |
| Data Preparation | 28/28 |
| Python Analytical Validation | 28/28 |
| Power BI Baseline DAX Validation | 31/31 |

Validation stages contain overlapping checks.

Interactive testing also covered slicer synchronisation,
individual and combined filters, and page navigation.

## Project Structure

    Manufacturing_Line_Productivity/
        data/
            raw/
            processed/
                powerbi/
        notebooks/
        dashboard/
        screenshots/
        visualisations/
        reports/
        validation/
        presentation/
        README.md

## Reproducing the Analysis

1. Obtain the authorised source dataset and data dictionary.
2. Install the required Python libraries.
3. Update local file paths where necessary.
4. Run the Jupyter Notebook sequentially.
5. Import the prepared Power BI datasets.
6. Configure the documented relationships and DAX measures.

## Analytical Limitations

- The dataset contains only 38 production batches.
- Production starts were recorded on five dates.
- Operator workloads and product assignments are unequal.
- Some products have limited observations.
- Operator-related downtime does not establish individual fault.
- Blank downtime values indicate no recorded downtime.
- Positive batch-factor records do not necessarily represent
  separate downtime incidents.
- The substantial delay threshold is an analytical screening rule.
- Improvement scenarios are not guaranteed outcomes.
- Some downtime categories require scrolling in the
  interactive dashboard.

## Conclusion

The manufacturing line achieved 64.02% production efficiency.

Machine adjustment, machine failure and inventory shortage
represent the primary opportunities for operational
investigation and improvement.

The project provides a reproducible analytical framework
for monitoring manufacturing performance and supporting
data-driven operational decisions.

## Acknowledgement

AnalystLab Africa — Data Analytics Internship,
Week 8, Batch F.

## Author

Praise Akubue-Williams

Data Analytics | Business Intelligence | Python | Power BI
