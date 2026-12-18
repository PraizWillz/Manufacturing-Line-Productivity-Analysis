#!/usr/bin/env python
# coding: utf-8

# # Manufacturing Line Productivity, Downtime and Operational Efficiency Analysis
# 
# **Programme:** AnalystLab Africa Experience Lab Internship
# 
# **Week:** 8
# 
# **Track:** Data Analytics
# 
# **Batch:** F
# 
# **Prepared by:** Praise Akubue-Williams
# 
# **Tools:** Python, Pandas, Jupyter Notebook, Power BI,
# Power Query, DAX and Excel
# 
# **Project Start Date:** 14 December 2026
# 
# ---
# 
# ## 1.0 Project Background and Business Understanding
# 
# ### Project Background
# 
# Manufacturing companies depend on efficient production
# processes to meet customer demand, minimise operational
# costs and maintain consistent product quality.
# 
# This project examines soda bottling production records
# to evaluate production efficiency, investigate downtime
# patterns and identify opportunities for operational
# improvement.
# 
# ### Business Problem
# 
# The company seeks to understand the factors contributing
# to production delays and assess how production performance
# varies across products and operators.
# 
# ### Project Objectives
# 
# - Calculate actual, standard and excess production time.
# - Measure overall production line efficiency.
# - Identify leading downtime factors by frequency and duration.
# - Evaluate operator performance while considering batch
#   counts and product assignments.
# - Investigate operator-related downtime categories.
# - Compare product performance against minimum batch times.
# - Reconcile recorded downtime with excess production time.
# - Develop an interactive four-page Power BI dashboard.
# - Provide evidence-based operational recommendations.
# 
# ### Key Stakeholders
# 
# - Production managers
# - Operations managers
# - Quality assurance teams
# - Maintenance teams
# - Production supervisors
# - Company management
# 
# ### Project Scope
# 
# The analysis covers 38 production batches, four operators,
# six products and twelve downtime factors recorded between
# 29 August and 3 September 2024.
# 
# ### Success Criteria
# 
# - Successfully inspect and prepare all four source tables.
# - Correctly calculate production durations, including
#   batches crossing midnight.
# - Validate table relationships and analytical calculations.
# - Investigate differences between recorded downtime
#   and excess production time.
# - Complete all required analytical investigations.
# - Develop four interactive Power BI dashboard pages.
# - Produce a documented, reproducible analysis with
#   practical recommendations.
# 
# ### Initial Limitations
# 
# - The dataset contains only 38 production batches.
# - The observation period is relatively short.
# - Operators may have different workloads and product
#   assignments.
# - Recorded downtime may differ from calculated excess
#   production time.
# - Findings cannot establish long-term manufacturing
#   performance or causal relationships.

# ## 2.1 Project Setup and File Import
# 
# This section establishes the project directory structure,
# imports the required Python libraries, preserves the
# original source files and loads the manufacturing workbook
# and data dictionary into the analytical environment.
# 
# The original source files will remain unchanged to support
# data integrity and reproducibility.

# In[1]:


import pandas as pd
import numpy as np
import matplotlib.pyplot as plt

from pathlib import Path
import shutil

pd.set_option("display.max_columns", None)

project_root = (
    Path.home()
    / "Documents"
    / "Manufacturing_Line_Productivity"
)

folders = [
    "data/raw",
    "data/processed",
    "data/processed/powerbi",
    "notebooks",
    "dashboard",
    "visualisations",
    "screenshots",
    "reports",
    "validation",
    "presentation"
]

for folder in folders:
    (project_root / folder).mkdir(
        parents=True,
        exist_ok=True
    )

print("Project location:", project_root)

folder_check = pd.DataFrame({
    "Folder": folders,
    "Created": [
        (project_root / folder).exists()
        for folder in folders
    ]
})

display(folder_check)


# In[2]:


downloads_folder = Path.home() / "Downloads"

raw_data_folder = project_root / "data" / "raw"
processed_data_folder = project_root / "data" / "processed"
reports_folder = project_root / "reports"
validation_folder = project_root / "validation"
powerbi_data_folder = processed_data_folder / "powerbi"

source_files = [
    "Manufacturing_Line_Productivity.xlsx",
    "data_dictionary_mlp.csv"
]

for filename in source_files:

    source = downloads_folder / filename
    destination = raw_data_folder / filename

    if destination.exists():
        print(f"Already available: {filename}")

    elif source.exists():
        shutil.copy2(source, destination)
        print(f"Copied successfully: {filename}")

    else:
        print(f"File not found: {filename}")

file_check = pd.DataFrame([
    {
        "File": filename,
        "Available": (raw_data_folder / filename).exists()
    }
    for filename in source_files
])

display(file_check)


# In[3]:


workbook_path = (
    raw_data_folder / "Manufacturing_Line_Productivity.xlsx"
)

dictionary_path = (
    raw_data_folder / "data_dictionary_mlp.csv"
)

workbook_tables = pd.read_excel(
    workbook_path,
    sheet_name=None
)

data_dictionary = pd.read_csv(dictionary_path)

print("Workbook tables:")

for sheet_name, dataframe in workbook_tables.items():
    print(
        f"{sheet_name}: "
        f"{dataframe.shape[0]} rows, "
        f"{dataframe.shape[1]} columns"
    )

print("\nData dictionary dimensions:")
print(data_dictionary.shape)

display(data_dictionary)


# ## 2.2 Data Dictionary Review and Initial Inspection
# 
# The supplied data dictionary is reviewed to understand
# the meaning of each field, its business relevance and
# the relationships between the manufacturing tables.
# 
# Each workbook table is inspected to identify its
# dimensions, column names, data types and representative
# records before performing data cleaning or transformation.

# In[4]:


table_inventory = pd.DataFrame([
    {
        "Table": sheet_name,
        "Rows": dataframe.shape[0],
        "Columns": dataframe.shape[1],
        "Total_Cells": dataframe.size
    }
    for sheet_name, dataframe in workbook_tables.items()
])

display(table_inventory)


# In[5]:


from IPython.display import display, Markdown

for sheet_name, dataframe in workbook_tables.items():

    display(Markdown(f"### {sheet_name}"))

    print("Dimensions:", dataframe.shape)

    display(dataframe.head())

    column_inventory = pd.DataFrame({
        "Column": dataframe.columns,
        "Data_Type": dataframe.dtypes.astype(str).values,
        "Non_Null": dataframe.notna().sum().values,
        "Missing": dataframe.isna().sum().values
    })

    display(column_inventory)


# ## 2.3 Data Quality Assessment
# 
# This section evaluates the quality, completeness,
# consistency and integrity of the manufacturing datasets.
# 
# Initial inspection identified an additional header row
# in the Line Downtime table. This structural issue is
# corrected in a working copy before conducting detailed
# data quality checks.
# 
# The assessment covers:
# 
# - Table structure and column names
# - Missing values and completeness
# - Duplicate records and identifiers
# - Referential integrity between tables
# - Invalid numerical values
# - Production time consistency
# - Downtime factor classifications
# 
# The original source tables remain unchanged throughout
# the assessment.

# In[6]:


line_productivity = workbook_tables["Line productivity"].copy()

products = workbook_tables["Products"].copy()

downtime_factors = workbook_tables["Downtime factors"].copy()

line_downtime = pd.read_excel(
    workbook_path,
    sheet_name="Line downtime",
    header=1
)

# Standardise downtime column names
line_downtime.columns = [
    "Batch" if str(col).strip() == "Batch"
    else str(int(float(col)))
    for col in line_downtime.columns
]

working_tables = {
    "Line Productivity": line_productivity,
    "Products": products,
    "Downtime Factors": downtime_factors,
    "Line Downtime": line_downtime
}

print("Corrected downtime dimensions:", line_downtime.shape)

display(line_downtime.head())

print("Corrected column names:")
print(line_downtime.columns.tolist())


# In[7]:


quality_records = []
missing_records = []

for name, df in working_tables.items():

    missing_cells = df.isna().sum().sum()

    quality_records.append({
        "Table": name,
        "Rows": len(df),
        "Columns": len(df.columns),
        "Total_Cells": df.size,
        "Missing_Cells": missing_cells,
        "Missing_Percentage": round(
            missing_cells / df.size * 100, 2
        ),
        "Duplicate_Rows": df.duplicated().sum(),
        "Rows_With_Missing_Values": df.isna().any(axis=1).sum()
    })

    for column in df.columns:

        missing_records.append({
            "Table": name,
            "Column": column,
            "Missing_Count": df[column].isna().sum(),
            "Missing_Percentage": round(
                df[column].isna().mean() * 100, 2
            )
        })

data_quality_summary = pd.DataFrame(quality_records)

missing_value_summary = pd.DataFrame(missing_records)

display(data_quality_summary)

display(
    missing_value_summary[
        missing_value_summary["Missing_Count"] > 0
    ].reset_index(drop=True)
)


# In[8]:


key_definitions = {
    "Line Productivity": "Batch",
    "Products": "Product",
    "Downtime Factors": "Factor",
    "Line Downtime": "Batch"
}

key_records = []

for name, key in key_definitions.items():

    df = working_tables[name]

    key_records.append({
        "Table": name,
        "Primary_Key": key,
        "Total_Records": len(df),
        "Unique_Keys": df[key].nunique(),
        "Missing_Keys": df[key].isna().sum(),
        "Duplicate_Keys": df[key].duplicated().sum()
    })

key_quality_summary = pd.DataFrame(key_records)

display(key_quality_summary)

# Referential integrity
relationship_checks = {
    "Production products missing from Products": sorted(
        set(line_productivity["Product"])
        - set(products["Product"])
    ),

    "Production batches missing from Line Downtime": sorted(
        set(line_productivity["Batch"])
        - set(line_downtime["Batch"])
    ),

    "Downtime batches missing from Line Productivity": sorted(
        set(line_downtime["Batch"])
        - set(line_productivity["Batch"])
    ),

    "Downtime columns missing from factor dictionary": sorted(
        set(line_downtime.columns.drop("Batch").astype(int))
        - set(downtime_factors["Factor"])
    ),

    "Factor IDs missing from Line Downtime": sorted(
        set(downtime_factors["Factor"])
        - set(line_downtime.columns.drop("Batch").astype(int))
    )
}

relationship_quality_summary = pd.DataFrame([
    {
        "Check": name,
        "Unmatched_Count": len(values),
        "Unmatched_Values": str(values),
        "Status": "Pass" if len(values) == 0 else "Fail"
    }
    for name, values in relationship_checks.items()
])

display(relationship_quality_summary)


# In[9]:


factor_columns = [
    col for col in line_downtime.columns
    if col != "Batch"
]

downtime_quality_records = []

for col in factor_columns:

    values = pd.to_numeric(
        line_downtime[col],
        errors="coerce"
    )

    downtime_quality_records.append({
        "Factor": int(col),
        "Total_Batches": len(values),
        "Blank_Values": line_downtime[col].isna().sum(),
        "Recorded_Values": values.notna().sum(),
        "Zero_Values": values.eq(0).sum(),
        "Positive_Values": values.gt(0).sum(),
        "Negative_Values": values.lt(0).sum(),
        "Invalid_Numeric_Values": (
            line_downtime[col].notna()
            & values.isna()
        ).sum(),
        "Total_Recorded_Minutes": values.sum()
    })

downtime_quality_summary = pd.DataFrame(
    downtime_quality_records
).merge(
    downtime_factors,
    on="Factor",
    how="left"
)

display(downtime_quality_summary)

print(
    "Batches with no recorded downtime:",
    line_downtime[factor_columns].isna().all(axis=1).sum()
)

print(
    "Total blank downtime cells:",
    line_downtime[factor_columns].isna().sum().sum()
)

print(
    "Total recorded downtime minutes:",
    downtime_quality_summary["Total_Recorded_Minutes"].sum()
)


# In[10]:


# Inspect production time formats
print("Start time value types:")
display(
    line_productivity["Start Time"]
    .map(lambda x: type(x).__name__)
    .value_counts()
)

print("End time value types:")
display(
    line_productivity["End Time"]
    .map(lambda x: type(x).__name__)
    .value_counts()
)

# Convert times temporarily for inspection
start_times = pd.to_timedelta(
    line_productivity["Start Time"].astype(str),
    errors="coerce"
)

end_times = pd.to_timedelta(
    line_productivity["End Time"].astype(str),
    errors="coerce"
)

midnight_candidates = line_productivity.loc[
    end_times < start_times
].copy()

same_time_batches = line_productivity.loc[
    end_times == start_times
].copy()

print("Potential midnight-crossing batches:")
display(midnight_candidates)

print("Batches with identical start and end times:")
display(same_time_batches)

consistency_summary = pd.DataFrame({
    "Check": [
        "Invalid production dates",
        "Invalid start times",
        "Invalid end times",
        "Non-positive minimum batch times",
        "Invalid operator error classifications",
        "Unique operators",
        "Unique products",
        "Unique downtime factors"
    ],

    "Result": [
        pd.to_datetime(
            line_productivity["Date"],
            errors="coerce"
        ).isna().sum(),

        start_times.isna().sum(),

        end_times.isna().sum(),

        products["Min batch time"].le(0).sum(),

        (~downtime_factors["Operator Error"].isin(
            ["Yes", "No"]
        )).sum(),

        line_productivity["Operator"].nunique(),

        products["Product"].nunique(),

        downtime_factors["Factor"].nunique()
    ]
})

display(consistency_summary)

print("Production date range:")
print(line_productivity["Date"].min())
print(line_productivity["Date"].max())

print("\nOperator batch counts:")
display(line_productivity["Operator"].value_counts())

print("\nProduct batch counts:")
display(line_productivity["Product"].value_counts())


# ## 2.4 Data Cleaning and Standardisation
# 
# The data quality assessment identified no duplicate
# records, missing primary keys or unmatched relationships.
# 
# However, the following issues require treatment:
# 
# 1. An additional header row in the Line Downtime table.
# 2. Blank downtime values across the twelve factor columns.
# 3. Mixed data types in the production End Time field.
# 4. Consistent column naming and analytical data types.
# 
# Blank downtime values are interpreted as no recorded
# downtime for the relevant batch-factor combination.
# 
# This assumption does not establish that unrecorded
# downtime did not occur.
# 
# The original datasets are preserved, and all cleaning
# decisions are documented to ensure reproducibility.

# In[11]:


from datetime import datetime, time, timedelta

unusual_end_times = line_productivity.loc[
    line_productivity["End Time"].map(
        lambda x: isinstance(x, datetime)
    )
].copy()

display(unusual_end_times)

for index, row in unusual_end_times.iterrows():

    print("Batch:", row["Batch"])
    print("Production date:", row["Date"])
    print("Start time:", repr(row["Start Time"]))
    print("End time:", repr(row["End Time"]))
    print("End time type:", type(row["End Time"]))


# In[12]:


clean_productivity = line_productivity.copy()
clean_products = products.copy()
clean_factors = downtime_factors.copy()
clean_downtime = line_downtime.copy()

# Standardise column names
clean_productivity = clean_productivity.rename(columns={
    "Start Time": "Start_Time",
    "End Time": "End_Time"
})

clean_products = clean_products.rename(columns={
    "Min batch time": "Min_Batch_Time"
})

clean_factors = clean_factors.rename(columns={
    "Operator Error": "Operator_Error"
})

# Standardise text values
text_columns = [
    (clean_productivity, ["Product", "Operator"]),
    (clean_products, ["Product", "Flavor", "Size"]),
    (clean_factors, ["Description", "Operator_Error"])
]

for df, columns in text_columns:

    for column in columns:

        df[column] = (
            df[column]
            .astype("string")
            .str.strip()
            .str.replace(r"\s+", " ", regex=True)
        )

# Standardise identifiers and dates
clean_productivity["Batch"] = (
    clean_productivity["Batch"].astype("int64")
)

clean_downtime["Batch"] = (
    clean_downtime["Batch"].astype("int64")
)

clean_factors["Factor"] = (
    clean_factors["Factor"].astype("int64")
)

clean_productivity["Date"] = pd.to_datetime(
    clean_productivity["Date"]
).dt.normalize()

clean_products["Min_Batch_Time"] = pd.to_numeric(
    clean_products["Min_Batch_Time"]
)

print("Column and text standardisation completed.")

display(clean_products)

display(clean_factors)


# In[13]:


# Preserve original blank-value information
downtime_blank_mask = clean_downtime[
    factor_columns
].isna().copy()

# Replace blank values with zero for analysis
clean_downtime[factor_columns] = (
    clean_downtime[factor_columns]
    .apply(pd.to_numeric, errors="raise")
    .fillna(0)
)

downtime_cleaning_summary = pd.DataFrame({
    "Metric": [
        "Original blank downtime cells",
        "Remaining blank downtime cells",
        "Positive downtime records",
        "Zero downtime values",
        "Original total recorded minutes",
        "Cleaned total recorded minutes",
        "Production batches retained"
    ],

    "Result": [
        downtime_blank_mask.sum().sum(),
        clean_downtime[factor_columns].isna().sum().sum(),
        clean_downtime[factor_columns].gt(0).sum().sum(),
        clean_downtime[factor_columns].eq(0).sum().sum(),
        line_downtime[factor_columns].sum().sum(),
        clean_downtime[factor_columns].sum().sum(),
        len(clean_downtime)
    ]
})

display(downtime_cleaning_summary)


# ## 2.5 Downtime Table Transformation
# 
# The original Line Downtime table stores downtime factor
# identifiers across twelve separate columns.
# 
# The table is transformed from wide format to long format
# using the Pandas melt function.
# 
# The transformed dataset contains one record per batch
# and downtime factor, supporting analysis by factor,
# product and operator.
# 
# All 456 possible batch-factor combinations are retained,
# including combinations with no recorded downtime.
# 
# An occurrence indicator identifies positive downtime
# records, while a separate indicator preserves information
# about originally blank values.
# 
# The downtime factor descriptions and operator-error
# classifications are incorporated from the supplied
# Downtime Factors table.

# In[14]:


downtime_long = clean_downtime.melt(
    id_vars="Batch",
    value_vars=factor_columns,
    var_name="Factor",
    value_name="Downtime_Minutes"
)

downtime_long["Factor"] = (
    downtime_long["Factor"].astype("int64")
)

# Transform the original blank-value indicator
blank_indicator = downtime_blank_mask.copy()

blank_indicator.insert(
    0,
    "Batch",
    clean_downtime["Batch"]
)

blank_indicator_long = blank_indicator.melt(
    id_vars="Batch",
    value_vars=factor_columns,
    var_name="Factor",
    value_name="Originally_Blank"
)

blank_indicator_long["Factor"] = (
    blank_indicator_long["Factor"].astype("int64")
)

downtime_long = downtime_long.merge(
    blank_indicator_long,
    on=["Batch", "Factor"],
    how="left",
    validate="one_to_one"
)

# Identify positive downtime occurrences
downtime_long["Downtime_Occurrence"] = (
    downtime_long["Downtime_Minutes"] > 0
).astype(int)

print("Transformed dimensions:", downtime_long.shape)

display(downtime_long.head(15))


# In[15]:


downtime_long = downtime_long.merge(
    clean_factors,
    on="Factor",
    how="left",
    validate="many_to_one"
)

downtime_long["Operator_Related_Flag"] = (
    downtime_long["Operator_Error"] == "Yes"
).astype(int)

downtime_long["Operator_Related_Downtime"] = np.where(
    downtime_long["Operator_Related_Flag"] == 1,
    downtime_long["Downtime_Minutes"],
    0
)

downtime_long = downtime_long.sort_values(
    ["Batch", "Factor"]
).reset_index(drop=True)

display(downtime_long.head(15))

print("Final transformed dimensions:", downtime_long.shape)


# In[16]:


downtime_transformation_checks = [
    (
        "Expected batch-factor combinations",
        38 * 12,
        len(downtime_long)
    ),
    (
        "Unique production batches",
        38,
        downtime_long["Batch"].nunique()
    ),
    (
        "Unique downtime factors",
        12,
        downtime_long["Factor"].nunique()
    ),
    (
        "Duplicate batch-factor combinations",
        0,
        downtime_long.duplicated(
            ["Batch", "Factor"]
        ).sum()
    ),
    (
        "Missing downtime descriptions",
        0,
        downtime_long["Description"].isna().sum()
    ),
    (
        "Missing operator error classifications",
        0,
        downtime_long["Operator_Error"].isna().sum()
    ),
    (
        "Original blank values preserved",
        395,
        downtime_long["Originally_Blank"].sum()
    ),
    (
        "Positive downtime occurrences",
        61,
        downtime_long["Downtime_Occurrence"].sum()
    ),
    (
        "Total recorded downtime minutes",
        1388,
        downtime_long["Downtime_Minutes"].sum()
    ),
    (
        "Batches without recorded downtime",
        3,
        downtime_long.groupby("Batch")[
            "Downtime_Minutes"
        ].sum().eq(0).sum()
    )
]

downtime_transformation_validation = pd.DataFrame(
    downtime_transformation_checks,
    columns=["Check", "Expected", "Actual"]
)

downtime_transformation_validation["Status"] = np.where(
    downtime_transformation_validation["Expected"]
    == downtime_transformation_validation["Actual"],
    "Pass",
    "Fail"
)

display(downtime_transformation_validation)

print(
    "Checks passed:",
    downtime_transformation_validation["Status"]
    .eq("Pass").sum(),
    "/",
    len(downtime_transformation_validation)
)


# ## 2.6 Table Relationships and Joins
# 
# The manufacturing tables are combined using their
# validated identifiers.
# 
# The production table is joined with the Products table
# to obtain product specifications and minimum batch times.
# 
# Downtime records are aggregated at batch level before
# being joined with production records.
# 
# Separate production and downtime fact tables are
# maintained to prevent duplication of production duration
# and standard production time.
# 
# The analytical model supports comparisons across
# products, operators, production dates and downtime factors.

# In[17]:


def extract_time(value):

    if isinstance(value, datetime):
        return value.time()

    if isinstance(value, time):
        return value

    return pd.to_datetime(str(value)).time()


clean_productivity["Start_Time"] = (
    clean_productivity["Start_Time"].apply(extract_time)
)

clean_productivity["End_Time"] = (
    clean_productivity["End_Time"].apply(extract_time)
)

# Construct complete production timestamps
clean_productivity["Start_DateTime"] = [
    datetime.combine(date.date(), start)
    for date, start in zip(
        clean_productivity["Date"],
        clean_productivity["Start_Time"]
    )
]

clean_productivity["End_DateTime"] = [
    datetime.combine(date.date(), end)
    for date, end in zip(
        clean_productivity["Date"],
        clean_productivity["End_Time"]
    )
]

# Identify batches crossing midnight
clean_productivity["Crosses_Midnight"] = (
    clean_productivity["End_DateTime"]
    < clean_productivity["Start_DateTime"]
)

clean_productivity.loc[
    clean_productivity["Crosses_Midnight"],
    "End_DateTime"
] += pd.Timedelta(days=1)

print("Midnight-crossing batches:")

display(
    clean_productivity.loc[
        clean_productivity["Crosses_Midnight"],
        [
            "Batch",
            "Operator",
            "Start_DateTime",
            "End_DateTime"
        ]
    ]
)


# In[18]:


production_analysis = clean_productivity.merge(
    clean_products,
    on="Product",
    how="left",
    validate="many_to_one"
)

print("Production table dimensions:",
      production_analysis.shape)

print("Missing product specifications:",
      production_analysis["Min_Batch_Time"].isna().sum())

display(production_analysis.head())


# In[19]:


batch_downtime_summary = (
    downtime_long.groupby("Batch", as_index=False)
    .agg(
        Total_Recorded_Downtime=(
            "Downtime_Minutes", "sum"
        ),
        Downtime_Occurrences=(
            "Downtime_Occurrence", "sum"
        ),
        Operator_Related_Downtime=(
            "Operator_Related_Downtime", "sum"
        )
    )
)

batch_downtime_summary["Non_Operator_Related_Downtime"] = (
    batch_downtime_summary["Total_Recorded_Downtime"]
    - batch_downtime_summary["Operator_Related_Downtime"]
)

production_analysis = production_analysis.merge(
    batch_downtime_summary,
    on="Batch",
    how="left",
    validate="one_to_one"
)

# Add batch characteristics to downtime analysis
downtime_analysis = downtime_long.merge(
    clean_productivity[
        ["Batch", "Date", "Product", "Operator"]
    ],
    on="Batch",
    how="left",
    validate="many_to_one"
)

print("Production analysis rows:",
      len(production_analysis))

print("Downtime analysis rows:",
      len(downtime_analysis))

display(production_analysis.head())


# ## 2.7 Production Time and Efficiency Calculations
# 
# Production performance indicators are calculated using
# the definitions provided in the assignment.
# 
# ### KPI Definitions
# 
# - Actual Production Time:
#   Elapsed minutes between production start and end.
# 
# - Standard Production Time:
#   Minimum batch time specified for the product.
# 
# - Excess Production Time:
#   Actual production time minus standard production time.
# 
# - Production Efficiency:
#   Total standard production time divided by total actual
#   production time, multiplied by 100.
# 
# - Recorded Downtime:
#   Sum of downtime minutes recorded across all factors.
# 
# - Downtime Reconciliation Difference:
#   Excess production time minus recorded downtime.
# 
# - Downtime Occurrence:
#   A batch-factor combination containing positive recorded
#   downtime minutes.
# 
# Overall and grouped efficiency calculations use the ratio
# of total standard time to total actual time rather than
# the arithmetic mean of individual batch efficiencies.
# 
# Recorded downtime is not added to actual production time,
# because elapsed production duration may already include
# these delays.

# In[20]:


production_analysis["Actual_Production_Time"] = (
    production_analysis["End_DateTime"]
    - production_analysis["Start_DateTime"]
).dt.total_seconds() / 60

production_analysis["Standard_Production_Time"] = (
    production_analysis["Min_Batch_Time"]
)

production_analysis["Excess_Production_Time"] = (
    production_analysis["Actual_Production_Time"]
    - production_analysis["Standard_Production_Time"]
)

production_analysis["Batch_Efficiency_Pct"] = (
    production_analysis["Standard_Production_Time"]
    / production_analysis["Actual_Production_Time"]
    * 100
)

production_analysis["Excess_Time_Pct"] = (
    production_analysis["Excess_Production_Time"]
    / production_analysis["Standard_Production_Time"]
    * 100
)

production_analysis["Downtime_Reconciliation_Difference"] = (
    production_analysis["Excess_Production_Time"]
    - production_analysis["Total_Recorded_Downtime"]
)

production_analysis["Has_Recorded_Downtime"] = (
    production_analysis["Total_Recorded_Downtime"] > 0
)

display(
    production_analysis[
        [
            "Batch",
            "Product",
            "Operator",
            "Actual_Production_Time",
            "Standard_Production_Time",
            "Excess_Production_Time",
            "Batch_Efficiency_Pct",
            "Total_Recorded_Downtime",
            "Downtime_Reconciliation_Difference"
        ]
    ].round(2)
)


# In[21]:


total_batches = production_analysis["Batch"].nunique()

total_actual_time = (
    production_analysis["Actual_Production_Time"].sum()
)

total_standard_time = (
    production_analysis["Standard_Production_Time"].sum()
)

total_excess_time = (
    production_analysis["Excess_Production_Time"].sum()
)

total_recorded_downtime = (
    production_analysis["Total_Recorded_Downtime"].sum()
)

overall_efficiency = (
    total_standard_time / total_actual_time * 100
)

preliminary_kpi_summary = pd.DataFrame({
    "Metric": [
        "Total Production Batches",
        "Total Actual Production Time (Minutes)",
        "Total Standard Production Time (Minutes)",
        "Total Excess Production Time (Minutes)",
        "Overall Production Efficiency (%)",
        "Total Recorded Downtime (Minutes)",
        "Operator-Related Downtime (Minutes)",
        "Non-Operator-Related Downtime (Minutes)",
        "Average Actual Batch Duration (Minutes)",
        "Average Excess Production Time (Minutes)",
        "Total Downtime Occurrences"
    ],

    "Value": [
        total_batches,
        total_actual_time,
        total_standard_time,
        total_excess_time,
        overall_efficiency,
        total_recorded_downtime,
        production_analysis[
            "Operator_Related_Downtime"
        ].sum(),
        production_analysis[
            "Non_Operator_Related_Downtime"
        ].sum(),
        production_analysis[
            "Actual_Production_Time"
        ].mean(),
        production_analysis[
            "Excess_Production_Time"
        ].mean(),
        production_analysis[
            "Downtime_Occurrences"
        ].sum()
    ]
})

display(preliminary_kpi_summary.round(2))


# In[22]:


difference = production_analysis[
    "Downtime_Reconciliation_Difference"
]

production_analysis["Reconciliation_Status"] = np.select(
    [
        np.isclose(difference, 0),
        difference > 0,
        difference < 0
    ],
    [
        "Matched",
        "Excess Time Greater Than Recorded Downtime",
        "Recorded Downtime Greater Than Excess Time"
    ],
    default="Unclassified"
)

reconciliation_summary = (
    production_analysis.groupby(
        "Reconciliation_Status",
        as_index=False
    )
    .agg(
        Batches=("Batch", "count"),
        Excess_Time=("Excess_Production_Time", "sum"),
        Recorded_Downtime=("Total_Recorded_Downtime", "sum"),
        Difference=(
            "Downtime_Reconciliation_Difference", "sum"
        )
    )
)

reconciliation_summary["Batch_Percentage"] = (
    reconciliation_summary["Batches"]
    / total_batches * 100
)

display(reconciliation_summary.round(2))

reconciliation_exceptions = production_analysis.loc[
    ~np.isclose(difference, 0),
    [
        "Batch",
        "Date",
        "Product",
        "Operator",
        "Actual_Production_Time",
        "Standard_Production_Time",
        "Excess_Production_Time",
        "Total_Recorded_Downtime",
        "Downtime_Reconciliation_Difference",
        "Reconciliation_Status"
    ]
].copy()

print("Batches with reconciliation differences:",
      len(reconciliation_exceptions))

display(reconciliation_exceptions)

print("Batches below minimum production time:",
      production_analysis[
          "Excess_Production_Time"
      ].lt(0).sum())

print("Total reconciliation difference:",
      difference.sum())


# ## 2.8 Data Modelling, Validation and Export
# 
# The prepared manufacturing datasets are organised into
# fact and dimension tables for Power BI.
# 
# The production fact table contains one record per batch,
# while the downtime fact table contains one record per
# batch and downtime factor.
# 
# Shared product, operator and date dimensions support
# consistent filtering across both fact tables.
# 
# The downtime factor dimension provides descriptions
# and operator-related classifications.
# 
# Validation checks confirm record counts, referential
# integrity, production calculations, downtime preservation
# and the accuracy of the midnight-crossing adjustment.
# 
# Validated datasets and supporting evidence are exported
# for subsequent analysis and dashboard development.

# In[23]:


# Dimension tables
dim_product = clean_products.copy()

dim_operator = pd.DataFrame({
    "Operator": sorted(
        clean_productivity["Operator"].unique()
    )
})

dim_downtime_factor = clean_factors.copy()

dim_date = pd.DataFrame({
    "Date": pd.date_range(
        start=clean_productivity["Date"].min(),
        end=clean_productivity["Date"].max(),
        freq="D"
    )
})

dim_date["Year"] = dim_date["Date"].dt.year
dim_date["Month"] = dim_date["Date"].dt.month
dim_date["Month_Name"] = dim_date["Date"].dt.month_name()
dim_date["Day"] = dim_date["Date"].dt.day
dim_date["Day_Name"] = dim_date["Date"].dt.day_name()

# Production fact table
fact_production = production_analysis[
    [
        "Batch",
        "Date",
        "Product",
        "Operator",
        "Start_DateTime",
        "End_DateTime",
        "Crosses_Midnight",
        "Actual_Production_Time",
        "Standard_Production_Time",
        "Excess_Production_Time",
        "Batch_Efficiency_Pct",
        "Excess_Time_Pct",
        "Total_Recorded_Downtime",
        "Downtime_Occurrences",
        "Operator_Related_Downtime",
        "Non_Operator_Related_Downtime",
        "Downtime_Reconciliation_Difference",
        "Reconciliation_Status",
        "Has_Recorded_Downtime"
    ]
].copy()

# Downtime fact table
fact_downtime = downtime_analysis[
    [
        "Batch",
        "Date",
        "Product",
        "Operator",
        "Factor",
        "Downtime_Minutes",
        "Originally_Blank",
        "Downtime_Occurrence",
        "Operator_Related_Flag",
        "Operator_Related_Downtime"
    ]
].copy()

powerbi_tables = {
    "Dim_Product": dim_product,
    "Dim_Operator": dim_operator,
    "Dim_Date": dim_date,
    "Dim_Downtime_Factor": dim_downtime_factor,
    "Fact_Production": fact_production,
    "Fact_Downtime": fact_downtime
}

powerbi_table_inventory = pd.DataFrame([
    {
        "Table": name,
        "Rows": len(df),
        "Columns": len(df.columns)
    }
    for name, df in powerbi_tables.items()
])

display(powerbi_table_inventory)


# In[24]:


relationship_register = pd.DataFrame(
    [
        ["Dim_Product", "Product",
         "Fact_Production", "Product"],

        ["Dim_Product", "Product",
         "Fact_Downtime", "Product"],

        ["Dim_Operator", "Operator",
         "Fact_Production", "Operator"],

        ["Dim_Operator", "Operator",
         "Fact_Downtime", "Operator"],

        ["Dim_Date", "Date",
         "Fact_Production", "Date"],

        ["Dim_Date", "Date",
         "Fact_Downtime", "Date"],

        ["Dim_Downtime_Factor", "Factor",
         "Fact_Downtime", "Factor"]
    ],

    columns=[
        "From_Table",
        "From_Column",
        "To_Table",
        "To_Column"
    ]
)

relationship_register["Cardinality"] = "One-to-many"
relationship_register["Filter_Direction"] = "Single"
relationship_register["Active"] = True

display(relationship_register)


# In[25]:


cleaning_decision_register = pd.DataFrame(
    [
        [
            "D01",
            "Additional downtime header row",
            "Read workbook using the second row as headers",
            "Preserves the 38 actual batch records"
        ],
        [
            "D02",
            "395 blank downtime values",
            "Replace with zero and preserve blank indicator",
            "Represents no recorded downtime, not proof of no delay"
        ],
        [
            "D03",
            "Mixed production end time types",
            "Extract time components",
            "Ensures consistent time calculations"
        ],
        [
            "D04",
            "Midnight-crossing production batch",
            "Add one day to the end timestamp",
            "Correctly calculates elapsed production duration"
        ],
        [
            "D05",
            "Inconsistent column naming conventions",
            "Standardise analytical column names",
            "Improves usability and reproducibility"
        ],
        [
            "D06",
            "Wide downtime table",
            "Transform to one row per batch and factor",
            "Supports detailed downtime analysis"
        ],
        [
            "D07",
            "Potential production time duplication",
            "Aggregate downtime before joining to production",
            "Preserves one record per production batch"
        ],
        [
            "D08",
            "Recorded downtime versus excess time differences",
            "Preserve original values and flag differences",
            "Avoids unsupported adjustments"
        ],
        [
            "D09",
            "Emergency stop has no recorded minutes",
            "Retain the downtime factor",
            "Preserves the complete source classification"
        ],
        [
            "D10",
            "Operator-related downtime classification",
            "Use the supplied Operator Error field",
            "Avoids unsupported attribution of responsibility"
        ]
    ],

    columns=[
        "Decision_ID",
        "Data_Quality_Issue",
        "Treatment",
        "Justification"
    ]
)

display(cleaning_decision_register)


# In[26]:


preparation_checks = [
    ("Production batch count", 38,
     len(fact_production)),

    ("Unique production batches", 38,
     fact_production["Batch"].nunique()),

    ("Downtime fact rows", 456,
     len(fact_downtime)),

    ("Unique products", 6,
     len(dim_product)),

    ("Unique operators", 4,
     len(dim_operator)),

    ("Unique downtime factors", 12,
     len(dim_downtime_factor)),

    ("Production dates", 6,
     len(dim_date)),

    ("Duplicate production batch keys", 0,
     fact_production["Batch"].duplicated().sum()),

    ("Duplicate downtime combinations", 0,
     fact_downtime.duplicated(
         ["Batch", "Factor"]
     ).sum()),

    ("Missing production values", 0,
     fact_production.isna().sum().sum()),

    ("Missing downtime values", 0,
     fact_downtime.isna().sum().sum()),

    ("Non-positive actual production durations", 0,
     fact_production["Actual_Production_Time"].le(0).sum()),

    ("Non-positive standard production durations", 0,
     fact_production["Standard_Production_Time"].le(0).sum()),

    ("Midnight-crossing batches", 1,
     fact_production["Crosses_Midnight"].sum()),

    ("Midnight batch duration", 130,
     fact_production.loc[
         fact_production["Batch"] == 422148,
         "Actual_Production_Time"
     ].sum()),

    ("Recorded downtime preserved", 1388,
     fact_downtime["Downtime_Minutes"].sum()),

    ("Production-level downtime preserved", 1388,
     fact_production["Total_Recorded_Downtime"].sum()),

    ("Downtime occurrences preserved", 61,
     fact_downtime["Downtime_Occurrence"].sum()),

    ("Original blank indicators preserved", 395,
     fact_downtime["Originally_Blank"].sum()),

    ("Operator and non-operator downtime reconciliation",
     total_recorded_downtime,
     (
         fact_production["Operator_Related_Downtime"]
         + fact_production["Non_Operator_Related_Downtime"]
     ).sum()),

    ("Excess production time reconciliation",
     total_actual_time - total_standard_time,
     total_excess_time)
]

# Validate all proposed Power BI relationships
for _, row in relationship_register.iterrows():

    parent = powerbi_tables[row["From_Table"]]
    child = powerbi_tables[row["To_Table"]]

    unmatched = (
        set(child[row["To_Column"]])
        - set(parent[row["From_Column"]])
    )

    preparation_checks.append(
        (
            f'{row["From_Table"]} to {row["To_Table"]}',
            0,
            len(unmatched)
        )
    )

final_preparation_validation = pd.DataFrame(
    preparation_checks,
    columns=["Check", "Expected", "Actual"]
)

final_preparation_validation["Status"] = np.where(
    np.isclose(
        final_preparation_validation["Expected"],
        final_preparation_validation["Actual"]
    ),
    "Pass",
    "Fail"
)

display(final_preparation_validation)

print(
    "Checks passed:",
    final_preparation_validation["Status"].eq("Pass").sum(),
    "/",
    len(final_preparation_validation)
)


# In[27]:


prepared_datasets = {
    "Cleaned_Line_Productivity": clean_productivity,
    "Cleaned_Products": clean_products,
    "Cleaned_Downtime_Factors": clean_factors,
    "Cleaned_Line_Downtime": clean_downtime,
    "Production_Analysis": production_analysis,
    "Downtime_Analysis": downtime_analysis,
    "Batch_Downtime_Summary": batch_downtime_summary
}

export_records = []

for name, df in prepared_datasets.items():

    path = processed_data_folder / f"{name}.csv"

    df.to_csv(path, index=False)

    export_records.append({
        "File": path.name,
        "Rows": len(df),
        "Available": path.exists()
    })

for name, df in powerbi_tables.items():

    path = powerbi_data_folder / f"{name}.csv"

    df.to_csv(path, index=False)

    export_records.append({
        "File": path.name,
        "Rows": len(df),
        "Available": path.exists()
    })

dataset_export_summary = pd.DataFrame(export_records)

display(dataset_export_summary)

print("Datasets exported:",
      dataset_export_summary["Available"].sum())


# In[28]:


evidence_tables = {
    "Table Inventory": table_inventory,
    "Data Dictionary": data_dictionary,
    "Data Quality": data_quality_summary,
    "Missing Values": missing_value_summary,
    "Key Quality": key_quality_summary,
    "Relationship Quality": relationship_quality_summary,
    "Downtime Quality": downtime_quality_summary,
    "Time Consistency": consistency_summary,
    "Cleaning Decisions": cleaning_decision_register,
    "Downtime Cleaning": downtime_cleaning_summary,
    "Downtime Validation": downtime_transformation_validation,
    "Preliminary KPIs": preliminary_kpi_summary,
    "Reconciliation Summary": reconciliation_summary,
    "Reconciliation Exceptions": reconciliation_exceptions,
    "PowerBI Table Inventory": powerbi_table_inventory,
    "Model Relationships": relationship_register,
    "Final Validation": final_preparation_validation,
    "Dataset Exports": dataset_export_summary
}

evidence_path = (
    reports_folder / "Data_Preparation_and_Quality_Evidence.xlsx"
)

with pd.ExcelWriter(
    evidence_path,
    engine="openpyxl"
) as writer:

    for sheet_name, df in evidence_tables.items():

        df.to_excel(
            writer,
            sheet_name=sheet_name,
            index=False
        )

final_preparation_validation.to_csv(
    validation_folder / "Final_Data_Preparation_Validation.csv",
    index=False
)

relationship_register.to_csv(
    reports_folder / "PowerBI_Relationship_Register.csv",
    index=False
)

cleaning_decision_register.to_csv(
    reports_folder / "Cleaning_Decision_Register.csv",
    index=False
)

reconciliation_exceptions.to_csv(
    validation_folder / "Downtime_Reconciliation_Exceptions.csv",
    index=False
)

print("Evidence workbook saved:", evidence_path.exists())
print("Evidence workbook sheets:", len(evidence_tables))
print("Prepared datasets:", len(prepared_datasets))
print("Power BI datasets:", len(powerbi_tables))
print("Data preparation exports completed.")


# ## 2.9 Data Preparation Conclusion
# 
# The manufacturing datasets were successfully inspected,
# cleaned, transformed and validated.
# 
# ### Preparation Outcomes
# 
# - All 38 production batches were retained.
# - All six products and four operators were preserved.
# - All twelve downtime factors were retained.
# - No duplicate records or unmatched identifiers were found.
# - The downtime table was transformed into 456 batch-factor
#   combinations.
# - The 395 originally blank downtime values were preserved
#   through an indicator and represented as zero recorded
#   downtime for analytical purposes.
# - One midnight-crossing batch was correctly processed,
#   resulting in an actual production duration of 130 minutes.
# - All 38 batches showed exact reconciliation between
#   excess production time and recorded downtime.
# - All 28 final data preparation validation checks passed.
# 
# ### Preliminary Production Results
# 
# - Total actual production time: 3,858 minutes.
# - Total standard production time: 2,470 minutes.
# - Total excess production time: 1,388 minutes.
# - Overall production efficiency: 64.02%.
# - Total recorded downtime: 1,388 minutes.
# - Operator-related downtime: 776 minutes.
# - Non-operator-related downtime: 612 minutes.
# - Recorded downtime occurrences: 61.
# 
# ### Data Readiness
# 
# The prepared datasets are ready for exploratory data
# analysis and Power BI dashboard development.
# 
# The original source files remain unchanged, and all
# cleaning decisions, assumptions and validation results
# have been documented.
# 
# The small sample size and short observation period remain
# important limitations when interpreting the findings.

# # 3.0 Exploratory Data Analysis
# 
# This stage investigates manufacturing production
# performance, downtime patterns, operator performance
# and product-level operational efficiency.
# 
# The analysis uses the cleaned, transformed and
# validated datasets prepared in Section 2.
# 
# ### Analytical Questions
# 
# 1. How efficiently is the production line operating?
# 2. Which batches experience substantial production delays?
# 3. Which downtime factors occur most frequently?
# 4. Which factors contribute the most downtime minutes?
# 5. How does production performance vary across operators?
# 6. Which operator-related downtime categories contribute
#    most to production delays?
# 7. How does efficiency vary across products?
# 8. What operational improvements should management
#    prioritise?
# 
# The analysis considers differences in production volume,
# product mix and minimum batch times.
# 
# Findings are descriptive and limited to the supplied
# production records.

# In[29]:


import pandas as pd
import numpy as np
import matplotlib.pyplot as plt

from pathlib import Path
from IPython.display import display

pd.set_option("display.max_columns", None)

project_root = (
    Path.home()
    / "Documents"
    / "Manufacturing_Line_Productivity"
)

processed_data_folder = project_root / "data" / "processed"
powerbi_data_folder = processed_data_folder / "powerbi"
reports_folder = project_root / "reports"
validation_folder = project_root / "validation"
visualisations_folder = project_root / "visualisations"

production_analysis = pd.read_csv(
    processed_data_folder / "Production_Analysis.csv",
    parse_dates=["Date", "Start_DateTime", "End_DateTime"]
)

downtime_analysis = pd.read_csv(
    processed_data_folder / "Downtime_Analysis.csv",
    parse_dates=["Date"]
)

clean_products = pd.read_csv(
    powerbi_data_folder / "Dim_Product.csv"
)

clean_factors = pd.read_csv(
    powerbi_data_folder / "Dim_Downtime_Factor.csv"
)

analysis_tables = {}

assert len(production_analysis) == 38
assert len(downtime_analysis) == 456

assert np.isclose(
    downtime_analysis["Downtime_Minutes"].sum(),
    1388
)

print("Production dataset:", production_analysis.shape)
print("Downtime dataset:", downtime_analysis.shape)
print("Product dataset:", clean_products.shape)
print("Downtime factor dataset:", clean_factors.shape)

print("\nValidated datasets loaded successfully.")


# ## 3.1 Production Efficiency Analysis
# 
# Production efficiency is evaluated by comparing actual
# production duration with the minimum batch time required
# for each product.
# 
# The analysis examines:
# 
# - Overall production efficiency.
# - Actual, standard and excess production time.
# - Daily production performance.
# - Distribution of batch efficiency.
# - Batches experiencing substantial production delays.
# 
# Grouped efficiency is calculated as total standard
# production time divided by total actual production time,
# multiplied by 100.
# 
# For descriptive investigation, a substantially delayed
# batch is defined as one whose actual production time
# is at least 50% greater than its minimum batch time.
# 
# This threshold is an analytical screening rule rather
# than an official company performance target or a
# statistical significance test.

# In[30]:


total_batches = production_analysis["Batch"].nunique()

total_actual = (
    production_analysis["Actual_Production_Time"].sum()
)

total_standard = (
    production_analysis["Standard_Production_Time"].sum()
)

total_excess = (
    production_analysis["Excess_Production_Time"].sum()
)

total_downtime = (
    downtime_analysis["Downtime_Minutes"].sum()
)

overall_efficiency = total_standard / total_actual * 100

overall_performance = pd.DataFrame({
    "Metric": [
        "Total Production Batches",
        "Actual Production Time (Minutes)",
        "Standard Production Time (Minutes)",
        "Excess Production Time (Minutes)",
        "Overall Production Efficiency (%)",
        "Excess Share of Actual Time (%)",
        "Recorded Downtime (Minutes)",
        "Average Actual Batch Time (Minutes)",
        "Average Excess Batch Time (Minutes)",
        "Median Actual Batch Time (Minutes)",
        "Minimum Batch Efficiency (%)",
        "Maximum Batch Efficiency (%)",
        "Batches Meeting Minimum Time",
        "Batches Exceeding Minimum Time"
    ],

    "Value": [
        total_batches,
        total_actual,
        total_standard,
        total_excess,
        overall_efficiency,
        total_excess / total_actual * 100,
        total_downtime,
        production_analysis["Actual_Production_Time"].mean(),
        production_analysis["Excess_Production_Time"].mean(),
        production_analysis["Actual_Production_Time"].median(),
        production_analysis["Batch_Efficiency_Pct"].min(),
        production_analysis["Batch_Efficiency_Pct"].max(),
        production_analysis["Excess_Production_Time"].eq(0).sum(),
        production_analysis["Excess_Production_Time"].gt(0).sum()
    ]
})

analysis_tables["Overall Performance"] = overall_performance

display(overall_performance.round(2))


# In[32]:


daily_performance = (
    production_analysis.groupby("Date", as_index=False)
    .agg(
        Batches=("Batch", "nunique"),
        Actual_Time=("Actual_Production_Time", "sum"),
        Standard_Time=("Standard_Production_Time", "sum"),
        Excess_Time=("Excess_Production_Time", "sum"),
        Recorded_Downtime=("Total_Recorded_Downtime", "sum"),
        Average_Batch_Time=("Actual_Production_Time", "mean")
    )
)

daily_performance["Efficiency_Pct"] = (
    daily_performance["Standard_Time"]
    / daily_performance["Actual_Time"] * 100
)

daily_performance["Downtime_Contribution_Pct"] = (
    daily_performance["Recorded_Downtime"]
    / total_downtime * 100
)

daily_performance = daily_performance.sort_values("Date")

analysis_tables["Daily Performance"] = daily_performance

# Round numerical columns only
def round_numeric(df, decimals=2):

    result = df.copy()

    numeric_columns = result.select_dtypes(
        include="number"
    ).columns

    result[numeric_columns] = (
        result[numeric_columns].round(decimals)
    )

    return result


display(round_numeric(daily_performance))

print("Highest efficiency production date:")

display(
    round_numeric(
        daily_performance.nlargest(1, "Efficiency_Pct")
    )
)

print("Lowest efficiency production date:")

display(
    round_numeric(
        daily_performance.nsmallest(1, "Efficiency_Pct")
    )
)


# In[33]:


batch_performance = production_analysis[
    [
        "Batch",
        "Date",
        "Product",
        "Operator",
        "Actual_Production_Time",
        "Standard_Production_Time",
        "Excess_Production_Time",
        "Excess_Time_Pct",
        "Batch_Efficiency_Pct",
        "Total_Recorded_Downtime"
    ]
].copy()

batch_performance["Substantial_Delay"] = (
    batch_performance["Excess_Time_Pct"] >= 50
)

substantially_delayed_batches = (
    batch_performance[
        batch_performance["Substantial_Delay"]
    ]
    .sort_values("Excess_Time_Pct", ascending=False)
    .reset_index(drop=True)
)

delay_summary = pd.DataFrame({
    "Metric": [
        "Total Batches",
        "Substantially Delayed Batches",
        "Substantially Delayed Batches (%)",
        "Downtime in Substantially Delayed Batches",
        "Share of Total Downtime (%)"
    ],

    "Value": [
        total_batches,
        len(substantially_delayed_batches),
        len(substantially_delayed_batches) / total_batches * 100,
        substantially_delayed_batches[
            "Total_Recorded_Downtime"
        ].sum(),
        substantially_delayed_batches[
            "Total_Recorded_Downtime"
        ].sum() / total_downtime * 100
    ]
})

analysis_tables["Batch Performance"] = batch_performance

analysis_tables["Substantial Delays"] = (
    substantially_delayed_batches
)

analysis_tables["Delay Summary"] = delay_summary

display(delay_summary.round(2))

display(round_numeric(substantially_delayed_batches))


# In[34]:


efficiency_distribution = (
    production_analysis[
        [
            "Actual_Production_Time",
            "Standard_Production_Time",
            "Excess_Production_Time",
            "Batch_Efficiency_Pct"
        ]
    ]
    .describe()
    .T
    .reset_index()
    .rename(columns={"index": "Metric"})
)

analysis_tables["Efficiency Distribution"] = (
    efficiency_distribution
)

display(efficiency_distribution.round(2))

# Identify the leading downtime factors in delayed batches
delayed_batch_factors = (
    downtime_analysis[
        downtime_analysis["Batch"].isin(
            substantially_delayed_batches["Batch"]
        )
    ]
    .groupby(["Factor", "Description"], as_index=False)
    .agg(
        Downtime_Minutes=("Downtime_Minutes", "sum"),
        Occurrences=("Downtime_Occurrence", "sum")
    )
    .sort_values("Downtime_Minutes", ascending=False)
)

analysis_tables["Delayed Batch Factors"] = (
    delayed_batch_factors
)

display(delayed_batch_factors.round(2))


# ## 3.2 Downtime Factor Analysis
# 
# Downtime records are analysed to identify the leading
# sources of production delays.
# 
# The analysis evaluates:
# 
# - Total recorded downtime by factor.
# - Frequency of positive downtime records.
# - Average downtime per recorded occurrence.
# - Percentage contribution to total downtime.
# - Cumulative downtime contribution.
# - Downtime distribution across products and operators.
# 
# A downtime occurrence represents a batch-factor
# combination with positive recorded minutes.
# 
# The source data does not identify individual incidents
# within each batch-factor combination. Consequently,
# occurrence counts should not be interpreted as exact
# counts of individual equipment failures or other incidents.
# 
# Factors with no recorded downtime are retained to
# preserve the complete source classification.

# In[35]:


factor_performance = (
    downtime_analysis.groupby(
        ["Factor", "Description", "Operator_Error"],
        as_index=False
    )
    .agg(
        Total_Downtime=("Downtime_Minutes", "sum"),
        Occurrences=("Downtime_Occurrence", "sum")
    )
)

factor_performance["Average_Downtime_Per_Occurrence"] = (
    factor_performance["Total_Downtime"]
    / factor_performance["Occurrences"].replace(0, np.nan)
)

factor_performance["Contribution_Pct"] = (
    factor_performance["Total_Downtime"]
    / total_downtime * 100
)

factor_performance["Affected_Batches_Pct"] = (
    factor_performance["Occurrences"]
    / total_batches * 100
)

factor_performance = (
    factor_performance
    .sort_values("Total_Downtime", ascending=False)
    .reset_index(drop=True)
)

factor_performance["Cumulative_Contribution_Pct"] = (
    factor_performance["Contribution_Pct"].cumsum()
)

factor_performance["Downtime_Rank"] = (
    factor_performance["Total_Downtime"]
    .rank(method="min", ascending=False)
    .astype(int)
)

factor_performance["Frequency_Rank"] = (
    factor_performance["Occurrences"]
    .rank(method="min", ascending=False)
    .astype(int)
)

analysis_tables["Downtime Factors"] = factor_performance

display(factor_performance.round(2))


# In[36]:


print("Top five factors by total downtime:")

display(
    factor_performance[
        [
            "Description",
            "Total_Downtime",
            "Occurrences",
            "Contribution_Pct",
            "Cumulative_Contribution_Pct"
        ]
    ].head(5).round(2)
)

print("Top five factors by frequency:")

display(
    factor_performance.sort_values(
        "Occurrences", ascending=False
    )[
        [
            "Description",
            "Occurrences",
            "Total_Downtime",
            "Average_Downtime_Per_Occurrence"
        ]
    ].head(5).round(2)
)

top_factor_summary = pd.DataFrame({
    "Metric": [
        "Top Three Factors Downtime",
        "Top Three Factors Contribution (%)",
        "Top Five Factors Downtime",
        "Top Five Factors Contribution (%)"
    ],

    "Value": [
        factor_performance.head(3)["Total_Downtime"].sum(),
        factor_performance.head(3)["Contribution_Pct"].sum(),
        factor_performance.head(5)["Total_Downtime"].sum(),
        factor_performance.head(5)["Contribution_Pct"].sum()
    ]
})

analysis_tables["Leading Factors Summary"] = (
    top_factor_summary
)

display(top_factor_summary.round(2))


# In[37]:


downtime_by_product_factor = pd.pivot_table(
    downtime_analysis,
    index="Product",
    columns="Description",
    values="Downtime_Minutes",
    aggfunc="sum",
    fill_value=0,
    margins=True,
    margins_name="Total"
)

downtime_by_operator_factor = pd.pivot_table(
    downtime_analysis,
    index="Operator",
    columns="Description",
    values="Downtime_Minutes",
    aggfunc="sum",
    fill_value=0,
    margins=True,
    margins_name="Total"
)

analysis_tables["Product Factor Matrix"] = (
    downtime_by_product_factor.reset_index()
)

analysis_tables["Operator Factor Matrix"] = (
    downtime_by_operator_factor.reset_index()
)

print("Downtime minutes by product and factor:")

display(downtime_by_product_factor)

print("Downtime minutes by operator and factor:")

display(downtime_by_operator_factor)


# In[38]:


downtime_classification = (
    downtime_analysis.groupby(
        "Operator_Error",
        as_index=False
    )
    .agg(
        Total_Downtime=("Downtime_Minutes", "sum"),
        Occurrences=("Downtime_Occurrence", "sum")
    )
)

downtime_classification["Classification"] = (
    downtime_classification["Operator_Error"].map({
        "Yes": "Operator-Related",
        "No": "Non-Operator-Related"
    })
)

downtime_classification["Contribution_Pct"] = (
    downtime_classification["Total_Downtime"]
    / total_downtime * 100
)

downtime_classification["Average_Downtime_Per_Occurrence"] = (
    downtime_classification["Total_Downtime"]
    / downtime_classification["Occurrences"].replace(0, np.nan)
)

analysis_tables["Downtime Classification"] = (
    downtime_classification
)

display(downtime_classification.round(2))


# ## 3.3 Operator Performance Analysis
# 
# Operator performance is evaluated across the four
# production line operators.
# 
# The analysis examines:
# 
# - Number of batches handled.
# - Total and average actual production time.
# - Total and average excess production time.
# - Production efficiency.
# - Total recorded downtime.
# - Operator-related downtime.
# - Non-operator-related downtime.
# - Average downtime per batch.
# - Product assignments and production workload.
# 
# Efficiency is calculated using the total standard time
# and total actual time associated with each operator.
# 
# Differences in workload and product mix are considered
# when interpreting performance.
# 
# Observed downtime classifications do not independently
# establish individual responsibility or causation.

# In[39]:


operator_performance = (
    production_analysis.groupby("Operator", as_index=False)
    .agg(
        Batches=("Batch", "nunique"),
        Products_Handled=("Product", "nunique"),
        Actual_Time=("Actual_Production_Time", "sum"),
        Standard_Time=("Standard_Production_Time", "sum"),
        Average_Actual_Time=("Actual_Production_Time", "mean"),
        Average_Standard_Time=("Standard_Production_Time", "mean"),
        Excess_Time=("Excess_Production_Time", "sum"),
        Average_Excess_Time=("Excess_Production_Time", "mean"),
        Total_Downtime=("Total_Recorded_Downtime", "sum"),
        Operator_Related_Downtime=("Operator_Related_Downtime", "sum"),
        Non_Operator_Related_Downtime=(
            "Non_Operator_Related_Downtime", "sum"
        ),
        Downtime_Occurrences=("Downtime_Occurrences", "sum")
    )
)

operator_performance["Efficiency_Pct"] = (
    operator_performance["Standard_Time"]
    / operator_performance["Actual_Time"] * 100
)

operator_performance["Average_Downtime_Per_Batch"] = (
    operator_performance["Total_Downtime"]
    / operator_performance["Batches"]
)

operator_performance["Average_Operator_Downtime_Per_Batch"] = (
    operator_performance["Operator_Related_Downtime"]
    / operator_performance["Batches"]
)

operator_performance["Workload_Share_Pct"] = (
    operator_performance["Batches"]
    / total_batches * 100
)

operator_performance["Downtime_Contribution_Pct"] = (
    operator_performance["Total_Downtime"]
    / total_downtime * 100
)

operator_performance["Operator_Related_Share_Pct"] = (
    operator_performance["Operator_Related_Downtime"]
    / operator_performance["Total_Downtime"].replace(0, np.nan)
    * 100
)

operator_performance = (
    operator_performance
    .sort_values("Efficiency_Pct", ascending=False)
    .reset_index(drop=True)
)

analysis_tables["Operator Performance"] = operator_performance

display(operator_performance.round(2))


# In[40]:


operator_product_mix = pd.crosstab(
    production_analysis["Operator"],
    production_analysis["Product"],
    margins=True,
    margins_name="Total"
)

operator_product_mix_pct = pd.crosstab(
    production_analysis["Operator"],
    production_analysis["Product"],
    normalize="index"
) * 100

analysis_tables["Operator Product Mix"] = (
    operator_product_mix.reset_index()
)

analysis_tables["Operator Product Mix Pct"] = (
    operator_product_mix_pct.reset_index()
)

print("Number of batches handled by product:")

display(operator_product_mix)

print("Product mix within each operator's workload (%):")

display(operator_product_mix_pct.round(2))


# In[41]:


operator_product_performance = (
    production_analysis.groupby(
        ["Product", "Operator"],
        as_index=False
    )
    .agg(
        Batches=("Batch", "nunique"),
        Actual_Time=("Actual_Production_Time", "sum"),
        Standard_Time=("Standard_Production_Time", "sum"),
        Average_Excess_Time=("Excess_Production_Time", "mean"),
        Total_Downtime=("Total_Recorded_Downtime", "sum"),
        Operator_Related_Downtime=("Operator_Related_Downtime", "sum")
    )
)

operator_product_performance["Efficiency_Pct"] = (
    operator_product_performance["Standard_Time"]
    / operator_product_performance["Actual_Time"] * 100
)

operator_product_performance["Downtime_Per_Batch"] = (
    operator_product_performance["Total_Downtime"]
    / operator_product_performance["Batches"]
)

operator_product_performance = (
    operator_product_performance.sort_values(
        ["Product", "Efficiency_Pct"],
        ascending=[True, False]
    )
)

analysis_tables["Operator Product Performance"] = (
    operator_product_performance
)

display(operator_product_performance.round(2))


# ## 3.4 Operator-Related Downtime Investigation
# 
# This section investigates downtime factors classified
# as operator-related in the supplied Downtime Factors
# table.
# 
# The analysis identifies:
# 
# - Leading operator-related downtime categories.
# - Operator-related downtime minutes by operator.
# - Frequency of operator-related downtime records.
# - Average operator-related downtime per batch.
# - Dominant operator-related factors for each operator.
# 
# The supplied classification is used without modification.
# 
# Operator-related downtime may reflect training needs,
# process design, equipment interaction or other operational
# conditions. The dataset does not establish individual fault.

# In[42]:


operator_related_records = downtime_analysis[
    downtime_analysis["Operator_Error"] == "Yes"
].copy()

total_operator_related = (
    operator_related_records["Downtime_Minutes"].sum()
)

operator_error_categories = (
    operator_related_records.groupby(
        ["Factor", "Description"],
        as_index=False
    )
    .agg(
        Total_Downtime=("Downtime_Minutes", "sum"),
        Occurrences=("Downtime_Occurrence", "sum")
    )
)

operator_error_categories["Share_Of_Operator_Downtime_Pct"] = (
    operator_error_categories["Total_Downtime"]
    / total_operator_related * 100
)

operator_error_categories["Share_Of_All_Downtime_Pct"] = (
    operator_error_categories["Total_Downtime"]
    / total_downtime * 100
)

operator_error_categories["Average_Downtime_Per_Occurrence"] = (
    operator_error_categories["Total_Downtime"]
    / operator_error_categories["Occurrences"].replace(0, np.nan)
)

operator_error_categories = (
    operator_error_categories.sort_values(
        "Total_Downtime", ascending=False
    )
)

analysis_tables["Operator Error Categories"] = (
    operator_error_categories
)

display(operator_error_categories.round(2))


# In[43]:


operator_error_details = (
    operator_related_records.groupby(
        ["Operator", "Description"],
        as_index=False
    )
    .agg(
        Total_Downtime=("Downtime_Minutes", "sum"),
        Occurrences=("Downtime_Occurrence", "sum")
    )
)

operator_error_details["Operator_Total_Downtime"] = (
    operator_error_details.groupby("Operator")[
        "Total_Downtime"
    ].transform("sum")
)

operator_error_details["Within_Operator_Share_Pct"] = (
    operator_error_details["Total_Downtime"]
    / operator_error_details["Operator_Total_Downtime"]
    .replace(0, np.nan) * 100
)

operator_error_details = (
    operator_error_details.sort_values(
        ["Operator", "Total_Downtime"],
        ascending=[True, False]
    )
)

operator_error_matrix = pd.pivot_table(
    operator_related_records,
    index="Operator",
    columns="Description",
    values="Downtime_Minutes",
    aggfunc="sum",
    fill_value=0,
    margins=True,
    margins_name="Total"
)

analysis_tables["Operator Error Details"] = (
    operator_error_details
)

analysis_tables["Operator Error Matrix"] = (
    operator_error_matrix.reset_index()
)

display(operator_error_details.round(2))

display(operator_error_matrix)


# In[44]:


positive_operator_errors = operator_error_details[
    operator_error_details["Total_Downtime"] > 0
].copy()

maximum_operator_error = (
    positive_operator_errors.groupby("Operator")[
        "Total_Downtime"
    ].transform("max")
)

leading_operator_errors = positive_operator_errors[
    positive_operator_errors["Total_Downtime"]
    == maximum_operator_error
].copy()

leading_operator_errors = leading_operator_errors.merge(
    operator_performance[
        ["Operator", "Batches", "Efficiency_Pct"]
    ],
    on="Operator",
    how="left",
    validate="many_to_one"
)

leading_operator_errors["Factor_Downtime_Per_Batch"] = (
    leading_operator_errors["Total_Downtime"]
    / leading_operator_errors["Batches"]
)

analysis_tables["Leading Operator Errors"] = (
    leading_operator_errors
)

display(leading_operator_errors.round(2))


# ## 3.5 Product Performance Analysis
# 
# Product performance is evaluated to identify differences
# in production duration, operational efficiency and
# recorded downtime.
# 
# The analysis examines:
# 
# - Number of batches produced per product.
# - Product-specific minimum batch time.
# - Total and average actual production time.
# - Total and average excess production time.
# - Production efficiency.
# - Total recorded downtime.
# - Average downtime per batch.
# - Downtime factors associated with each product.
# 
# Products are compared relative to their respective
# minimum batch times rather than assuming that all
# products require the same production duration.
# 
# Production volume and sample size are considered when
# interpreting differences in product performance.

# In[45]:


product_performance = (
    production_analysis.groupby("Product", as_index=False)
    .agg(
        Batches=("Batch", "nunique"),
        Operators_Involved=("Operator", "nunique"),
        Actual_Time=("Actual_Production_Time", "sum"),
        Standard_Time=("Standard_Production_Time", "sum"),
        Average_Actual_Time=("Actual_Production_Time", "mean"),
        Excess_Time=("Excess_Production_Time", "sum"),
        Average_Excess_Time=("Excess_Production_Time", "mean"),
        Total_Downtime=("Total_Recorded_Downtime", "sum"),
        Operator_Related_Downtime=("Operator_Related_Downtime", "sum"),
        Downtime_Occurrences=("Downtime_Occurrences", "sum")
    )
)

product_performance = product_performance.merge(
    clean_products,
    on="Product",
    how="left",
    validate="one_to_one"
)

product_performance["Efficiency_Pct"] = (
    product_performance["Standard_Time"]
    / product_performance["Actual_Time"] * 100
)

product_performance["Average_Downtime_Per_Batch"] = (
    product_performance["Total_Downtime"]
    / product_performance["Batches"]
)

product_performance["Relative_Delay_Pct"] = (
    product_performance["Excess_Time"]
    / product_performance["Standard_Time"] * 100
)

product_performance["Production_Volume_Share_Pct"] = (
    product_performance["Batches"]
    / total_batches * 100
)

product_performance["Downtime_Contribution_Pct"] = (
    product_performance["Total_Downtime"]
    / total_downtime * 100
)

product_performance = (
    product_performance
    .sort_values("Efficiency_Pct", ascending=False)
    .reset_index(drop=True)
)

analysis_tables["Product Performance"] = product_performance

display(product_performance.round(2))


# In[46]:


product_factor_details = (
    downtime_analysis.groupby(
        ["Product", "Description"],
        as_index=False
    )
    .agg(
        Total_Downtime=("Downtime_Minutes", "sum"),
        Occurrences=("Downtime_Occurrence", "sum")
    )
)

product_factor_details["Product_Total_Downtime"] = (
    product_factor_details.groupby("Product")[
        "Total_Downtime"
    ].transform("sum")
)

product_factor_details["Within_Product_Contribution_Pct"] = (
    product_factor_details["Total_Downtime"]
    / product_factor_details["Product_Total_Downtime"]
    .replace(0, np.nan) * 100
)

product_factor_details = (
    product_factor_details.sort_values(
        ["Product", "Total_Downtime"],
        ascending=[True, False]
    )
)

analysis_tables["Product Factor Details"] = (
    product_factor_details
)

display(
    product_factor_details[
        product_factor_details["Total_Downtime"] > 0
    ].round(2)
)


# In[47]:


positive_product_factors = product_factor_details[
    product_factor_details["Total_Downtime"] > 0
].copy()

maximum_product_downtime = (
    positive_product_factors.groupby("Product")[
        "Total_Downtime"
    ].transform("max")
)

leading_product_factors = positive_product_factors[
    positive_product_factors["Total_Downtime"]
    == maximum_product_downtime
].copy()

leading_product_factors = leading_product_factors.merge(
    product_performance[
        ["Product", "Batches", "Efficiency_Pct"]
    ],
    on="Product",
    how="left",
    validate="many_to_one"
)

analysis_tables["Leading Product Factors"] = (
    leading_product_factors
)

display(leading_product_factors.round(2))

print("Product with highest total downtime:")

display(
    product_performance.nlargest(1, "Total_Downtime")
    .round(2)
)

print("Product with highest relative production delay:")

display(
    product_performance.nlargest(1, "Relative_Delay_Pct")
    .round(2)
)


# ## 3.6 Consolidated Business Findings and Recommendations
# 
# ### 3.6.1 Production Efficiency
# 
# The manufacturing line recorded an overall production
# efficiency of 64.02%, with 3,858 minutes of actual
# production time against 2,470 minutes of standard
# production time.
# 
# The remaining 1,388 minutes represent excess production
# time, accounting for 35.98% of actual production time.
# 
# A total of 21 batches (55.26%) exceeded their minimum
# production time by at least 50%.
# 
# These substantially delayed batches accounted for
# 1,105 minutes, representing 79.61% of total downtime.
# 
# Batch 422111 recorded the highest relative delay of
# 125%, while batch 422147 recorded the highest absolute
# delay of 107 minutes.
# 
# ### 3.6.2 Daily Production Performance
# 
# The dataset covers six calendar days, with production
# batches recorded as starting on five dates.
# 
# September 2 recorded the highest downtime of 503 minutes,
# representing 36.24% of total downtime, and the lowest
# daily efficiency of 61.75%.
# 
# September 3 recorded the highest daily efficiency of
# 75.38%. However, only one batch started on that date,
# limiting the reliability of direct daily comparisons.
# 
# ### 3.6.3 Downtime Concentration
# 
# Machine adjustment was the leading downtime factor,
# accounting for 332 minutes across 12 positive
# batch-factor records.
# 
# Machine failure and inventory shortage contributed
# 254 and 225 minutes respectively.
# 
# The three leading downtime factors accounted for
# 811 minutes, representing 58.43% of total downtime.
# 
# The five leading factors collectively accounted for
# 80.40% of recorded downtime.
# 
# These findings identify a concentrated set of operational
# issues that management should prioritise.
# 
# ### 3.6.4 Operator Performance
# 
# Charlie recorded the highest overall production
# efficiency of 66.84%, followed by Dee at 64.08%,
# Dennis at 63.17% and Mac at 60.94%.
# 
# Charlie and Dee each handled 11 batches, while
# Dennis and Mac each handled eight batches.
# 
# Dee recorded the lowest average downtime per batch
# at 33.64 minutes, while Mac recorded the highest
# at 41.50 minutes.
# 
# Within LE-600 production, Charlie achieved 82.19%
# efficiency compared with Mac's 58.06%, with each
# operator handling three batches.
# 
# These differences warrant investigation into production
# conditions, product assignments, equipment settings
# and operating procedures.
# 
# The results do not establish individual fault or
# long-term operator competence.
# 
# ### 3.6.5 Operator-Related Downtime
# 
# Operator-related factors accounted for 776 minutes,
# representing 55.91% of total recorded downtime.
# 
# Machine adjustment contributed 42.78% of operator-related
# downtime and was the leading operator-related category
# for Charlie, Dee and Dennis.
# 
# Batch change was the leading category for Mac,
# accounting for 130 minutes and 67.71% of his
# operator-related downtime.
# 
# The findings indicate opportunities to improve
# machine setup, batch change procedures and
# operational support.
# 
# ### 3.6.6 Product Performance
# 
# LE-600 recorded the highest production efficiency
# at 68.05%, followed by DC-600 at 67.61%.
# 
# CO-600 generated the highest total downtime of
# 494 minutes but also accounted for 39.47% of
# production volume.
# 
# Machine failure was the leading downtime factor
# for CO-600 and DC-600.
# 
# Machine adjustment was the leading downtime factor
# for CO-2L and RB-600.
# 
# Batch change was the leading downtime factor
# for LE-600 and OR-600.
# 
# OR-600 recorded the lowest efficiency at 44.44%.
# However, this result represents only one batch
# and should not be generalised.
# 
# ### 3.6.7 Downtime Reconciliation
# 
# Recorded downtime matched calculated excess production
# time for all 38 production batches.
# 
# The total reconciliation difference was zero minutes.
# 
# No adjustments to the original production durations
# or recorded downtime values were required.

# In[48]:


recommendations = pd.DataFrame(
    [
        [
            "R01",
            "Machine Adjustment",
            "332 minutes; 23.92% of total downtime",
            "Standardise machine setup procedures, introduce "
            "pre-production checklists and provide refresher training.",
            "Production and Engineering",
            "High",
            "Machine adjustment minutes per batch"
        ],
        [
            "R02",
            "Machine Failure",
            "254 minutes across 11 positive records",
            "Review equipment failure logs and establish "
            "preventive maintenance schedules.",
            "Maintenance Team",
            "High",
            "Machine failure minutes per batch"
        ],
        [
            "R03",
            "Inventory Shortage",
            "225 minutes; 16.21% of total downtime",
            "Introduce material availability checks before "
            "production and improve inventory replenishment planning.",
            "Inventory and Production Planning",
            "High",
            "Inventory shortage minutes per batch"
        ],
        [
            "R04",
            "Batch Change",
            "160 minutes, including 130 associated with Mac",
            "Review changeover procedures, prepare required "
            "materials in advance and provide targeted support.",
            "Production Supervisors",
            "High",
            "Average batch change downtime"
        ],
        [
            "R05",
            "Batch Coding Error",
            "145 minutes across six positive records",
            "Introduce batch coding verification and "
            "pre-production quality checks.",
            "Quality Assurance",
            "Medium",
            "Batch coding error occurrence rate"
        ],
        [
            "R06",
            "Substantially Delayed Batches",
            "21 batches contributed 79.61% of downtime",
            "Conduct structured reviews of substantially "
            "delayed batches to identify recurring conditions.",
            "Operations Management",
            "High",
            "Percentage of substantially delayed batches"
        ],
        [
            "R07",
            "Operator Performance",
            "Efficiency ranged from 60.94% to 66.84%",
            "Compare operators under similar production "
            "conditions and encourage knowledge sharing.",
            "Production Supervisors",
            "Medium",
            "Product-specific operator efficiency"
        ],
        [
            "R08",
            "Product Performance",
            "CO-600 contributed 494 downtime minutes",
            "Investigate machine failures and material "
            "shortages during CO-600 production.",
            "Production and Maintenance",
            "High",
            "CO-600 downtime per batch"
        ],
        [
            "R09",
            "Limited Observation Period",
            "38 batches across five recorded start dates",
            "Collect additional production records, equipment "
            "details and operating condition information.",
            "Operations and Data Teams",
            "Medium",
            "Production data completeness"
        ],
        [
            "R10",
            "Performance Monitoring",
            "Overall production efficiency of 64.02%",
            "Implement regular dashboard reviews and monitor "
            "efficiency, downtime and improvement outcomes.",
            "Operations Management",
            "High",
            "Overall production efficiency"
        ]
    ],
    columns=[
        "Recommendation_ID",
        "Focus_Area",
        "Supporting_Evidence",
        "Recommended_Action",
        "Suggested_Owner",
        "Priority",
        "Monitoring_KPI"
    ]
)

analysis_tables["Recommendations"] = recommendations

display(recommendations)


# In[49]:


scenario_records = []

for reduction_pct in [0, 10, 20, 30]:

    minutes_saved = (
        total_downtime * reduction_pct / 100
    )

    remaining_downtime = (
        total_downtime - minutes_saved
    )

    scenario_actual_time = (
        total_actual - minutes_saved
    )

    scenario_efficiency = (
        total_standard / scenario_actual_time * 100
    )

    scenario_records.append({
        "Downtime_Reduction_Pct": reduction_pct,
        "Minutes_Saved": minutes_saved,
        "Remaining_Downtime": remaining_downtime,
        "Scenario_Actual_Time": scenario_actual_time,
        "Scenario_Efficiency_Pct": scenario_efficiency,
        "Efficiency_Improvement_Points": (
            scenario_efficiency - overall_efficiency
        )
    })

improvement_scenarios = pd.DataFrame(scenario_records)

analysis_tables["Improvement Scenarios"] = (
    improvement_scenarios
)

display(improvement_scenarios.round(2))


# ## 3.7 Analytical Validation and Exports
# 
# Analytical results are validated against the prepared
# production and downtime datasets to ensure consistency
# across all aggregation levels.
# 
# Validation covers production volume, actual production
# time, standard production time, excess production time,
# recorded downtime, operator-related downtime and
# downtime occurrence counts.
# 
# Percentage contributions are checked to ensure they
# reconcile to the appropriate totals.
# 
# The validated analytical tables, recommendations and
# illustrative improvement scenarios are exported to
# support dashboard development, business reporting
# and presentation preparation.
# 
# ### Analytical Limitations
# 
# - The dataset contains only 38 production batches.
# - Production starts were recorded on five dates.
# - Product and operator sample sizes are unequal.
# - OR-600 is represented by only one batch.
# - Operator-related classifications do not establish
#   individual responsibility.
# - Blank downtime values represent no recorded downtime.
# - Downtime occurrences represent positive batch-factor
#   records rather than individual incident counts.
# - The 50% substantial delay threshold is an analytical
#   screening rule, not an official performance target.
# - Improvement scenarios are illustrative and do not
#   represent forecasts or guaranteed outcomes.

# In[50]:


analytical_checks = [
    (
        "Daily production batch count",
        total_batches,
        daily_performance["Batches"].sum()
    ),
    (
        "Daily actual production time",
        total_actual,
        daily_performance["Actual_Time"].sum()
    ),
    (
        "Daily standard production time",
        total_standard,
        daily_performance["Standard_Time"].sum()
    ),
    (
        "Daily recorded downtime",
        total_downtime,
        daily_performance["Recorded_Downtime"].sum()
    ),
    (
        "Operator batch count",
        total_batches,
        operator_performance["Batches"].sum()
    ),
    (
        "Operator actual production time",
        total_actual,
        operator_performance["Actual_Time"].sum()
    ),
    (
        "Operator standard production time",
        total_standard,
        operator_performance["Standard_Time"].sum()
    ),
    (
        "Operator recorded downtime",
        total_downtime,
        operator_performance["Total_Downtime"].sum()
    ),
    (
        "Product batch count",
        total_batches,
        product_performance["Batches"].sum()
    ),
    (
        "Product actual production time",
        total_actual,
        product_performance["Actual_Time"].sum()
    ),
    (
        "Product standard production time",
        total_standard,
        product_performance["Standard_Time"].sum()
    ),
    (
        "Product recorded downtime",
        total_downtime,
        product_performance["Total_Downtime"].sum()
    ),
    (
        "Downtime factor total",
        total_downtime,
        factor_performance["Total_Downtime"].sum()
    ),
    (
        "Downtime occurrence count",
        61,
        factor_performance["Occurrences"].sum()
    ),
    (
        "Downtime factor contribution percentage",
        100,
        factor_performance["Contribution_Pct"].sum()
    ),
    (
        "Operator-related downtime total",
        776,
        operator_error_categories["Total_Downtime"].sum()
    ),
    (
        "Operator-specific error downtime",
        776,
        operator_error_details["Total_Downtime"].sum()
    ),
    (
        "Product-specific factor downtime",
        total_downtime,
        product_factor_details["Total_Downtime"].sum()
    ),
    (
        "Operator-product batch count",
        total_batches,
        operator_product_performance["Batches"].sum()
    ),
    (
        "Operator-product downtime",
        total_downtime,
        operator_product_performance["Total_Downtime"].sum()
    ),
    (
        "Product volume contribution percentage",
        100,
        product_performance["Production_Volume_Share_Pct"].sum()
    ),
    (
        "Operator workload contribution percentage",
        100,
        operator_performance["Workload_Share_Pct"].sum()
    ),
    (
        "Substantially delayed batch count",
        21,
        len(substantially_delayed_batches)
    ),
    (
        "Substantially delayed batch downtime",
        1105,
        substantially_delayed_batches[
            "Total_Recorded_Downtime"
        ].sum()
    ),
    (
        "Delayed batch factor downtime",
        1105,
        delayed_batch_factors["Downtime_Minutes"].sum()
    ),
    (
        "Overall production efficiency",
        64.02,
        round(overall_efficiency, 2)
    ),
    (
        "Recorded downtime and excess time",
        total_excess,
        total_downtime
    ),
    (
        "Improvement scenario baseline efficiency",
        overall_efficiency,
        improvement_scenarios.loc[
            improvement_scenarios[
                "Downtime_Reduction_Pct"
            ] == 0,
            "Scenario_Efficiency_Pct"
        ].iloc[0]
    )
]

analytical_validation = pd.DataFrame(
    analytical_checks,
    columns=["Check", "Expected", "Actual"]
)

analytical_validation["Status"] = np.where(
    np.isclose(
        analytical_validation["Expected"],
        analytical_validation["Actual"]
    ),
    "Pass",
    "Fail"
)

analysis_tables["Analytical Validation"] = (
    analytical_validation
)

display(analytical_validation.round(2))

print(
    "Checks passed:",
    analytical_validation["Status"].eq("Pass").sum(),
    "/",
    len(analytical_validation)
)


# In[51]:


analytical_report_path = (
    reports_folder
    / "Manufacturing_Analytical_Results.xlsx"
)

assert analytical_validation["Status"].eq("Pass").all(), (
    "Resolve failed analytical checks before exporting."
)

with pd.ExcelWriter(
    analytical_report_path,
    engine="openpyxl"
) as writer:

    for sheet_name, dataframe in analysis_tables.items():

        dataframe.to_excel(
            writer,
            sheet_name=sheet_name[:31],
            index=False
        )

analytical_validation.to_csv(
    validation_folder / "Analytical_Validation.csv",
    index=False
)

recommendations.to_csv(
    reports_folder / "Operational_Recommendations.csv",
    index=False
)

print("Analytical workbook saved:",
      analytical_report_path.exists())

print("Analytical workbook sheets:",
      len(analysis_tables))

print("Analytical validation saved:",
      (validation_folder / "Analytical_Validation.csv").exists())

print("Recommendations saved:",
      (reports_folder / "Operational_Recommendations.csv").exists())

print("\nAnalytical exports completed successfully.")


# ## 3.8 Exploratory Data Analysis Conclusion
# 
# The exploratory data analysis was successfully completed
# using the cleaned and validated manufacturing datasets.
# 
# ### Key Analytical Findings
# 
# - Overall production efficiency was 64.02%.
# - Total recorded downtime was 1,388 minutes.
# - 21 batches experienced substantial production delays.
# - Substantially delayed batches accounted for 79.61%
#   of total recorded downtime.
# - Machine adjustment was the leading downtime factor,
#   contributing 332 minutes.
# - The three leading downtime factors accounted for
#   58.43% of total downtime.
# - Operator-related factors accounted for 55.91%
#   of total recorded downtime.
# - Charlie recorded the highest operator efficiency
#   at 66.84%.
# - LE-600 recorded the highest product efficiency
#   at 68.05%.
# - CO-600 contributed the highest total downtime
#   of 494 minutes.
# 
# ### Operational Recommendations
# 
# Ten evidence-based operational recommendations were
# developed to address production inefficiency,
# equipment-related delays, inventory shortages,
# batch changes and performance monitoring.
# 
# Illustrative downtime reduction scenarios demonstrated
# the potential efficiency improvements associated with
# reductions in recorded downtime.
# 
# ### Analytical Validation and Documentation
# 
# All 28 analytical validation checks passed.
# 
# The analytical results were exported into an Excel
# workbook containing 26 worksheets.
# 
# Supporting validation results and operational
# recommendations were also exported.
# 
# ### Dashboard Readiness
# 
# The analytical results and prepared datasets are
# ready for Power BI data modelling, DAX measure
# development and interactive dashboard creation.
# 
# All findings remain subject to the limitations
# of the small sample size and short observation period.

# # 5.0 Analytical Business Report
# 
# This section generates the final analytical business
# report for the Manufacturing Line Productivity,
# Downtime and Operational Efficiency Analysis project.
# 
# The report consolidates validated Python analysis
# and Power BI dashboard findings into actionable
# business insights and operational recommendations.

# In[52]:


try:
    import docx
    print("python-docx is installed and ready.")

except ImportError:
    print("python-docx needs to be installed.")


# In[53]:


get_ipython().run_line_magic('pip', 'install python-docx')


# In[54]:


from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pathlib import Path

document = Document()

report_folder = (
    Path.home()
    / "Documents"
    / "Manufacturing_Line_Productivity"
    / "reports"
)

report_folder.mkdir(parents=True, exist_ok=True)

report_path = (
    report_folder
    / "Manufacturing_Line_Productivity_Business_Report.docx"
)

# Page settings
section = document.sections[0]

section.top_margin = Inches(0.75)
section.bottom_margin = Inches(0.75)
section.left_margin = Inches(0.8)
section.right_margin = Inches(0.8)

# Colours
navy = "14213D"
blue = "2563EB"
teal = "0D9488"
slate = "334155"
light_grey = "F1F5F9"

# Document styles
normal_style = document.styles["Normal"]

normal_style.font.name = "Calibri"
normal_style.font.size = Pt(11)
normal_style.font.color.rgb = RGBColor.from_string(slate)

normal_style.paragraph_format.space_after = Pt(6)

for level in range(1, 4):

    style = document.styles[f"Heading {level}"]

    style.font.name = "Calibri"
    style.font.color.rgb = RGBColor.from_string(navy)
    style.font.bold = True
    style.font.size = Pt(18 if level == 1 else 13)

# Helper functions
def add_heading(text, level=1):
    document.add_heading(text, level=level)


def add_paragraph(text):
    document.add_paragraph(text)


def add_bullet(text):
    document.add_paragraph(text, style="List Bullet")


def shade_cell(cell, fill):

    tc_pr = cell._tc.get_or_add_tcPr()

    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), fill)

    tc_pr.append(shading)


def add_table(headers, rows):

    table = document.add_table(
        rows=1,
        cols=len(headers)
    )

    table.style = "Table Grid"

    for i, header in enumerate(headers):

        cell = table.rows[0].cells[i]
        cell.text = str(header)

        shade_cell(cell, navy)

        for run in cell.paragraphs[0].runs:
            run.font.bold = True
            run.font.size = Pt(10)
            run.font.color.rgb = RGBColor(255, 255, 255)

    # Repeat header on subsequent pages
    header_properties = table.rows[0]._tr.get_or_add_trPr()
    repeat_header = OxmlElement("w:tblHeader")
    header_properties.append(repeat_header)

    for index, row in enumerate(rows):

        cells = table.add_row().cells

        for i, value in enumerate(row):

            cells[i].text = str(value)

            if index % 2 == 0:
                shade_cell(cells[i], light_grey)

            for paragraph in cells[i].paragraphs:

                paragraph.paragraph_format.space_after = Pt(3)

                for run in paragraph.runs:
                    run.font.size = Pt(10)

    document.add_paragraph()


# Header
header = section.header.paragraphs[0]

header.text = "ANALYSTLAB AFRICA | WEEK 8 | DATA ANALYTICS"

header.alignment = WD_ALIGN_PARAGRAPH.RIGHT

for run in header.runs:
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor.from_string(blue)


# Footer
footer = section.footer.paragraphs[0]

footer.alignment = WD_ALIGN_PARAGRAPH.CENTER

footer.add_run(
    "Manufacturing Line Productivity | "
    "Praise Akubue-Williams | "
)

page_field = OxmlElement("w:fldSimple")
page_field.set(qn("w:instr"), "PAGE")

footer._p.append(page_field)

for run in footer.runs:
    run.font.size = Pt(9)


# COVER PAGE
document.add_paragraph()

title = document.add_paragraph()

title.alignment = WD_ALIGN_PARAGRAPH.CENTER

run = title.add_run(
    "MANUFACTURING LINE\n"
    "PRODUCTIVITY"
)

run.bold = True
run.font.size = Pt(32)
run.font.color.rgb = RGBColor.from_string(navy)

subtitle = document.add_paragraph()

subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

run = subtitle.add_run(
    "Downtime and Operational Efficiency Analysis"
)

run.font.size = Pt(18)
run.font.color.rgb = RGBColor.from_string(teal)

document.add_paragraph()

details = [
    "Analytical Business Report",
    "AnalystLab Africa Internship",
    "Week 8 | Batch F | Data Analytics Track",
    "Prepared by: Praise Akubue-Williams",
    "Reporting period: 29 August – 3 September 2024",
    "Submission date: 18 December 2026",
    "Tools: Python, Pandas, Power BI and DAX"
]

for text in details:

    paragraph = document.add_paragraph(text)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

document.add_page_break()


# 1. EXECUTIVE SUMMARY
add_heading("1. Executive Summary")

add_paragraph(
    "This report evaluates manufacturing line productivity "
    "and operational efficiency using 38 production batches "
    "across six products and four operators. The analysis "
    "examines production duration, downtime concentration, "
    "operator performance and product-level efficiency."
)

add_paragraph(
    "The manufacturing line achieved an overall production "
    "efficiency of 64.02%, recording 3,858 minutes of actual "
    "production time against 2,470 minutes of standard "
    "production time. Recorded downtime amounted to "
    "1,388 minutes."
)

add_table(
    ["Performance Indicator", "Result"],
    [
        ["Total production batches", "38"],
        ["Actual production time", "3,858 minutes"],
        ["Standard production time", "2,470 minutes"],
        ["Recorded downtime", "1,388 minutes"],
        ["Production efficiency", "64.02%"],
        ["Substantially delayed batches", "21 (55.26%)"],
        ["Operator-related downtime", "776 minutes (55.91%)"],
        ["Positive downtime records", "61"]
    ]
)

add_paragraph(
    "Machine adjustment, machine failure and inventory "
    "shortage collectively contributed 58.43% of recorded "
    "downtime. Management should prioritise machine setup "
    "standardisation, preventive maintenance and material "
    "availability checks."
)


# 2. BUSINESS PROBLEM
add_heading("2. Business Problem and Objectives")

add_paragraph(
    "Manufacturing operations experience production delays "
    "that reduce operational efficiency and increase the "
    "time required to complete production batches."
)

add_paragraph(
    "The objective is to identify the major sources of "
    "production inefficiency and provide evidence-based "
    "recommendations that support operational improvement."
)

for text in [
    "Measure actual production time against minimum batch time.",
    "Identify the leading downtime factors.",
    "Evaluate operator performance while considering workload and product mix.",
    "Assess product-level production efficiency.",
    "Identify recurring operator-related downtime categories.",
    "Develop practical recommendations and an interactive dashboard."
]:
    add_bullet(text)


# 3. DATA UNDERSTANDING
add_heading("3. Data Understanding")

add_table(
    ["Source Table", "Records", "Purpose"],
    [
        ["Line Productivity", "38", "Batch production records"],
        ["Products", "6", "Product details and minimum times"],
        ["Downtime Factors", "12", "Downtime classifications"],
        ["Line Downtime", "38", "Batch-level downtime values"]
    ]
)

add_paragraph(
    "The dataset covers six consecutive calendar dates, "
    "with production starts recorded on five dates. "
    "Four operators and six products are represented."
)

add_paragraph(
    "The supplied data dictionary was reviewed to understand "
    "field definitions, relationships and downtime classifications."
)


# 4. METHODOLOGY
add_heading("4. Analytical Methodology")

add_heading("4.1 Data Preparation", 2)

for text in [
    "Inspected source tables for missing values, duplicate records and inconsistent data types.",
    "Validated primary keys and relationships between production, product and downtime tables.",
    "Transformed the wide downtime table into 456 batch-factor records.",
    "Preserved indicators identifying originally blank downtime values.",
    "Treated blank downtime values as no recorded downtime for analytical purposes.",
    "Corrected the date rollover for a batch that crossed midnight.",
    "Combined production and product information using the appropriate product identifiers.",
    "Prepared six datasets for Power BI data modelling."
]:
    add_bullet(text)

add_heading("4.2 Performance Calculations", 2)

add_table(
    ["Metric", "Calculation"],
    [
        ["Actual production time", "End datetime minus start datetime"],
        ["Standard production time", "Product-specific minimum batch time"],
        ["Excess production time", "Actual time minus standard time"],
        ["Production efficiency", "Total standard time / total actual time × 100"],
        ["Downtime contribution", "Factor downtime / total downtime × 100"],
        ["Relative production delay", "Excess time / standard time × 100"],
        ["Substantial delay", "Actual time at least 50% above standard time"]
    ]
)

add_paragraph(
    "The substantial delay threshold is an analytical "
    "screening rule selected for this project rather than "
    "an official company performance standard."
)

add_heading("4.3 Power BI Data Model", 2)

add_paragraph(
    "The Power BI model uses two fact tables and four "
    "dimension tables connected through seven active "
    "one-to-many relationships with single-direction "
    "filtering."
)

add_paragraph(
    "The model supports analysis by date, product, "
    "operator and downtime factor without directly "
    "connecting the two fact tables."
)


# 5. PRODUCTION PERFORMANCE
add_heading("5. Production Performance")

add_table(
    ["Metric", "Result"],
    [
        ["Average actual batch time", "101.53 minutes"],
        ["Average standard batch time", "65.00 minutes"],
        ["Average excess time", "36.53 minutes"],
        ["Median batch duration", "100 minutes"],
        ["Overall production efficiency", "64.02%"],
        ["Batches with recorded downtime", "35"],
        ["Batches without recorded downtime", "3"],
        ["Substantially delayed batches", "21"],
        ["Downtime from substantially delayed batches", "1,105 minutes"]
    ]
)

add_paragraph(
    "Substantially delayed batches accounted for 79.61% "
    "of total downtime, indicating that production "
    "improvement efforts should include detailed reviews "
    "of these batches."
)

add_paragraph(
    "Batch 422111 recorded the highest relative delay "
    "of 125%, while batch 422147 recorded the highest "
    "absolute delay of 107 minutes."
)

add_heading("5.1 Daily Production Performance", 2)

daily_rows = []

for _, row in daily_performance.iterrows():

    daily_rows.append([
        pd.Timestamp(row["Date"]).strftime("%d %b %Y"),
        int(row["Batches"]),
        f'{row["Actual_Time"]:,.0f}',
        f'{row["Standard_Time"]:,.0f}',
        f'{row["Recorded_Downtime"]:,.0f}',
        f'{row["Efficiency_Pct"]:.2f}%'
    ])

add_table(
    ["Date", "Batches", "Actual", "Standard", "Downtime", "Efficiency"],
    daily_rows
)

add_paragraph(
    "September 2 recorded the highest daily downtime "
    "of 503 minutes and the lowest daily efficiency "
    "of 61.75%. September 3 recorded 75.38% efficiency, "
    "although only one batch started on that date."
)


# 6. DOWNTIME ANALYSIS
add_heading("6. Downtime Analysis")

factor_rows = []

for _, row in factor_performance.iterrows():

    factor_rows.append([
        row["Description"],
        f'{row["Total_Downtime"]:,.0f}',
        int(row["Occurrences"]),
        f'{row["Contribution_Pct"]:.2f}%',
        row["Operator_Error"]
    ])

add_table(
    [
        "Downtime Factor",
        "Minutes",
        "Occurrences",
        "Contribution",
        "Operator-Related"
    ],
    factor_rows
)

add_paragraph(
    "Machine adjustment was the leading downtime factor "
    "by both duration and frequency, contributing "
    "332 minutes across 12 positive batch-factor records."
)

add_paragraph(
    "Machine failure contributed 254 minutes, while "
    "inventory shortage contributed 225 minutes."
)

add_paragraph(
    "The three leading factors accounted for 58.43% "
    "of total downtime. The five leading factors "
    "accounted for 80.40%, demonstrating a concentration "
    "of operational improvement opportunities."
)

add_heading("6.1 Downtime Classification", 2)

add_table(
    ["Classification", "Minutes", "Contribution"],
    [
        ["Operator-related", "776", "55.91%"],
        ["Non-operator-related", "612", "44.09%"],
        ["Total", "1,388", "100%"]
    ]
)

add_paragraph(
    "Operator-related classifications follow the supplied "
    "downtime factor definitions and do not establish "
    "individual responsibility for production delays."
)


# 7. OPERATOR PERFORMANCE
add_heading("7. Operator Performance")

operator_rows = []

for _, row in operator_performance.iterrows():

    operator_rows.append([
        row["Operator"],
        int(row["Batches"]),
        f'{row["Efficiency_Pct"]:.2f}%',
        f'{row["Average_Actual_Time"]:.2f}',
        f'{row["Average_Excess_Time"]:.2f}',
        f'{row["Total_Downtime"]:,.0f}',
        f'{row["Operator_Related_Downtime"]:,.0f}'
    ])

add_table(
    [
        "Operator",
        "Batches",
        "Efficiency",
        "Avg. Actual",
        "Avg. Excess",
        "Downtime",
        "Related"
    ],
    operator_rows
)

add_paragraph(
    "Charlie recorded the highest overall efficiency "
    "at 66.84%, while Mac recorded 60.94%. "
    "Charlie and Dee each handled 11 batches, "
    "compared with eight batches each for Dennis and Mac."
)

add_paragraph(
    "Dee recorded the lowest average downtime per batch "
    "at 33.64 minutes, while Mac recorded 41.50 minutes."
)

add_heading("7.1 Product-Matched Operator Comparison", 2)

add_table(
    ["Product", "Operator", "Batches", "Efficiency"],
    [
        ["LE-600", "Charlie", "3", "82.19%"],
        ["LE-600", "Mac", "3", "58.06%"],
        ["CO-600", "Charlie", "5", "66.08%"],
        ["CO-600", "Dee", "6", "65.81%"],
        ["CO-600", "Dennis", "4", "61.07%"],
        ["RB-600", "Dennis", "3", "65.45%"],
        ["RB-600", "Dee", "4", "59.55%"]
    ]
)

add_paragraph(
    "The LE-600 comparison identifies a 24.13 percentage "
    "point efficiency difference between two operators "
    "handling three batches each. Further investigation "
    "of equipment conditions, batch changes and operating "
    "procedures is required before attributing causes."
)

add_heading("7.2 Leading Operator-Related Categories", 2)

leading_operator_rows = []

for _, row in leading_operator_errors.iterrows():

    leading_operator_rows.append([
        row["Operator"],
        row["Description"],
        f'{row["Total_Downtime"]:,.0f}',
        f'{row["Within_Operator_Share_Pct"]:.2f}%'
    ])

add_table(
    ["Operator", "Leading Category", "Minutes", "Related Share"],
    leading_operator_rows
)

add_paragraph(
    "Machine adjustment was the leading operator-related "
    "category for Charlie, Dee and Dennis. Batch change "
    "was the leading category for Mac, accounting for "
    "67.71% of his operator-related downtime."
)


# 8. PRODUCT PERFORMANCE
add_heading("8. Product Performance")

product_rows = []

for _, row in product_performance.iterrows():

    product_rows.append([
        row["Product"],
        int(row["Batches"]),
        f'{row["Min_Batch_Time"]:.0f}',
        f'{row["Average_Actual_Time"]:.2f}',
        f'{row["Efficiency_Pct"]:.2f}%',
        f'{row["Total_Downtime"]:,.0f}'
    ])

add_table(
    [
        "Product",
        "Batches",
        "Minimum",
        "Avg. Actual",
        "Efficiency",
        "Downtime"
    ],
    product_rows
)

add_paragraph(
    "LE-600 recorded the highest product efficiency "
    "at 68.05%. CO-600 contributed the highest total "
    "downtime of 494 minutes but also represented "
    "39.47% of total production volume."
)

add_paragraph(
    "OR-600 recorded the lowest efficiency at 44.44%, "
    "but only one batch was observed. This result "
    "should not be generalised to future production."
)

add_heading("8.1 Leading Downtime Factors by Product", 2)

product_factor_rows = []

for _, row in leading_product_factors.iterrows():

    product_factor_rows.append([
        row["Product"],
        row["Description"],
        f'{row["Total_Downtime"]:,.0f}',
        f'{row["Within_Product_Contribution_Pct"]:.2f}%'
    ])

add_table(
    ["Product", "Leading Factor", "Minutes", "Product Share"],
    product_factor_rows
)


# 9. RECOMMENDATIONS
add_heading("9. Operational Recommendations")

for _, row in recommendations.iterrows():

    add_heading(
        f'{row["Recommendation_ID"]} — {row["Focus_Area"]}',
        2
    )

    add_paragraph(
        f'Evidence: {row["Supporting_Evidence"]}'
    )

    add_paragraph(
        f'Action: {row["Recommended_Action"]}'
    )

    add_paragraph(
        f'Suggested owner: {row["Suggested_Owner"]} | '
        f'Priority: {row["Priority"]}'
    )

    add_paragraph(
        f'Monitoring KPI: {row["Monitoring_KPI"]}'
    )


# 10. SCENARIO ANALYSIS
add_heading("10. Illustrative Improvement Scenarios")

scenario_rows = []

for _, row in improvement_scenarios.iterrows():

    scenario_rows.append([
        f'{row["Downtime_Reduction_Pct"]:.0f}%',
        f'{row["Minutes_Saved"]:.1f}',
        f'{row["Remaining_Downtime"]:.1f}',
        f'{row["Scenario_Efficiency_Pct"]:.2f}%',
        f'{row["Efficiency_Improvement_Points"]:.2f} pp'
    ])

add_table(
    [
        "Reduction",
        "Minutes Saved",
        "Remaining Downtime",
        "Efficiency",
        "Improvement"
    ],
    scenario_rows
)

add_paragraph(
    "A hypothetical 20% reduction in recorded downtime "
    "would save 277.6 minutes and increase production "
    "efficiency to approximately 68.99%, assuming "
    "unchanged production volume and standard time."
)

add_paragraph(
    "These scenarios are illustrative calculations, "
    "not forecasts or guaranteed operational outcomes."
)


# 11. DASHBOARD
add_heading("11. Interactive Power BI Dashboard")

add_table(
    ["Dashboard Page", "Business Purpose"],
    [
        ["Production Overview", "Monitor overall efficiency and production volume"],
        ["Downtime Analysis", "Identify leading downtime factors and contributions"],
        ["Operator Performance", "Compare workload, efficiency and related downtime"],
        ["Product Performance", "Evaluate product-level time and efficiency"]
    ]
)

add_paragraph(
    "The dashboard includes synchronised date, product "
    "and operator slicers, page navigation, KPI cards "
    "and interactive charts."
)

add_paragraph(
    "The dashboard supports investigation of production "
    "performance across multiple business dimensions."
)


# 12. VALIDATION
add_heading("12. Testing and Validation")

add_table(
    ["Validation Stage", "Checks Passed"],
    [
        ["Referential integrity", "5/5"],
        ["Downtime transformation", "10/10"],
        ["Data preparation", "28/28"],
        ["Python analytical validation", "28/28"],
        ["Power BI baseline DAX validation", "31/31"]
    ]
)

add_paragraph(
    "The validation stages include overlapping checks "
    "and should not be interpreted as independent tests."
)

add_paragraph(
    "Recorded downtime reconciled exactly with calculated "
    "excess production time for all 38 batches, with "
    "a total reconciliation difference of zero minutes."
)

add_paragraph(
    "Interactive dashboard testing covered product, "
    "operator, date and combined filter selections, "
    "along with slicer synchronisation and navigation."
)

add_paragraph(
    "Power BI baseline results were cross-checked "
    "against the validated Python analytical results."
)


# 13. LIMITATIONS
add_heading("13. Analytical Limitations")

limitations = [
    "The dataset contains only 38 production batches.",
    "Production starts were recorded on five dates.",
    "Operator workloads and product assignments are unequal.",
    "OR-600 is represented by only one batch.",
    "Operator-related downtime classifications do not establish individual fault.",
    "Blank downtime values indicate no recorded downtime rather than confirmed absence of delays.",
    "Downtime occurrences represent positive batch-factor records, not necessarily individual incidents.",
    "The substantial delay threshold is an analytical screening rule.",
    "Improvement scenarios assume constant production volume and standard time.",
    "Downtime factor filters affect the downtime fact table rather than directly filtering the production fact table.",
    "Some downtime categories require scrolling in the interactive dashboard and may not appear in the static PDF export."
]

for limitation in limitations:
    add_bullet(limitation)


# 14. CONCLUSION
add_heading("14. Conclusion")

add_paragraph(
    "The manufacturing line recorded 64.02% production "
    "efficiency, with 1,388 minutes of recorded downtime. "
    "The concentration of downtime in machine adjustment, "
    "machine failure and inventory shortage provides "
    "clear priorities for operational investigation."
)

add_paragraph(
    "Management should focus on standardised operating "
    "procedures, preventive maintenance, inventory "
    "availability, batch change improvements and "
    "regular performance monitoring."
)

add_paragraph(
    "The interactive Power BI dashboard and supporting "
    "Python analysis provide a reproducible foundation "
    "for monitoring manufacturing performance and "
    "evaluating future improvement initiatives."
)


# 15. REFERENCES AND SUPPORTING FILES
add_heading("15. References and Supporting Files")

for text in [
    "Manufacturing_Line_Productivity.xlsx — source dataset.",
    "data_dictionary_mlp.csv — supplied data dictionary.",
    "AnalystLab Africa Week 8 Batch F Assignment — project brief.",
    "Manufacturing_Analytical_Results.xlsx — detailed analytical results.",
    "Data_Preparation_and_Quality_Evidence.xlsx — preparation evidence.",
    "Analytical_Validation.csv — analytical validation results.",
    "Manufacturing_Line_Productivity_Dashboard.pbix — interactive dashboard.",
    "Manufacturing_Line_Productivity_Dashboard.pdf — dashboard export."
]:
    add_bullet(text)


# SAVE REPORT
document.save(report_path)

print("Business report generated successfully.")
print("File exists:", report_path.exists())
print("Saved to:", report_path)


# # 6.0 Project Documentation and File Organisation
# 
# This section organises the final project deliverables,
# exports the Python analysis script, generates the
# README documentation and verifies the availability
# of the required submission files.
# 
# The objective is to ensure reproducibility,
# accessibility and professional project presentation.

# In[55]:


from pathlib import Path
import shutil
import pandas as pd
import nbformat
from nbconvert import PythonExporter

project_root = (
    Path.home()
    / "Documents"
    / "Manufacturing_Line_Productivity"
)

notebook_source = (
    Path.home()
    / "Documents"
    / "Manufacturing_Line_Productivity_Analysis.ipynb"
)

notebook_folder = project_root / "notebooks"
notebook_folder.mkdir(parents=True, exist_ok=True)

print("Project folder exists:", project_root.exists())
print("Source notebook exists:", notebook_source.exists())
print("Notebook folder:", notebook_folder)


# In[56]:


readme_content = """# Manufacturing Line Productivity and Operational Efficiency Analysis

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
"""

readme_path = project_root / "README.md"

readme_path.write_text(
    readme_content,
    encoding="utf-8"
)

print("README generated successfully.")
print("File exists:", readme_path.exists())
print("Saved to:", readme_path)


# In[ ]:




