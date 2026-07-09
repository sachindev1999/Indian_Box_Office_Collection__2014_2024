# 🎬 Indian Cinema Analytics – Microsoft Fabric End-to-End Data Engineering Project

---

## 📖 Project Overview

**Indian Cinema Analytics** is an end-to-end Data Engineering project built using **Microsoft Fabric** following the **Medallion Architecture (Bronze → Silver → Gold)**.

The project processes **52 CSV files** containing Indian cinema data, performs large-scale data transformation using **PySpark**, builds a dimensional data warehouse, creates a **Semantic Model**, and delivers interactive business insights through **Power BI dashboards**.

This project demonstrates industry-standard data engineering practices including data ingestion, transformation, dimensional modeling, pipeline orchestration, performance optimization, and automated reporting.

---

## 🏗️ Architecture

```text
                    CSV Files (52)
                          │
                          ▼
                Bronze Layer (Raw Data)
                          │
                          ▼
          Silver Layer (Data Cleansing & Validation)
                          │
                          ▼
      Gold Layer (Fact & Dimension Tables)
                          │
                          ▼
               Semantic Model (Star Schema)
                          │
                          ▼
               Power BI Dashboard & Reports
```

---

## 🛠️ Technology Stack

- Microsoft Fabric
- Lakehouse
- Data Factory Pipelines
- PySpark
- Delta Lake
- SQL Endpoint
- Semantic Model
- Power BI
- DAX

---

# 📂 Step 1: Bronze Layer – Data Ingestion

A **Lakehouse** named **LH_Movies** was created to store all project data.

Initially, **52 CSV files** were uploaded into the **Lakehouse Files** section.

To automate ingestion, a pipeline named **FullLoad_Pipeline** was created to consolidate all CSV files into a single Delta table.

### Activities Used

- 📄 Metadata Activity
- 🔁 ForEach Activity
- 📥 Copy Data Activity

---

## 📄 Metadata Activity

The Metadata activity retrieves all files available in the Lakehouse Files folder.

Its output dynamically generates the list of CSV files which is passed to the **ForEach Activity**.

---

## 🔁 ForEach Activity

Since multiple CSV files need to be processed, a **ForEach** activity iterates through every file.

Configuration:

- Sequential Execution
- Dynamic File Processing
- Prevents write conflicts while appending data

Dynamic Expression

```text
@activity('Metadata').output.childItems
```

![image alt](https://github.com/sachindav111/Indian_Box_Office_Collection__2014_2024/blob/61a56c3efc6ad1ad578a01b601cec5aea094776a/images/Bronze%20layer%20Pipeline.png)

---

## 📥 Copy Data Activity

Inside the ForEach activity, the Copy Data activity loads each CSV into a single Delta table.

### Source

Dynamic File Name

```text
@item().name
```

### Destination

- Lakehouse : **LH_Movies**
- Schema : **Bronze**
- Table : **indiancinema_2014_2024**
- Write Mode : **Append**

### Performance Optimization

✅ V-Order Optimization Enabled

---

### Bronze Layer Output

```
Bronze.indiancinema_2014_2024
```

---

# 🧹 Step 2: Silver Layer – Data Cleansing & Transformation

A PySpark notebook named **Silver_Notebook** was developed to clean and standardize the Bronze layer data.

### Transformations Performed

- ✅ Read Bronze Delta Table
- ✅ Remove Duplicate Records
- ✅ Validate Records
- ✅ Verify Schema Consistency
- ✅ Convert Data Types
- ✅ Handle Null Values
- ✅ Standardize Data
- ✅ Write Data to Silver Layer
- ✅ Optimize Delta Table

---

### Performance Optimization

```sql
OPTIMIZE Silver.silver_indiancinematable;
```

---

### Silver Layer Output

```
Silver.silver_indiancinematable
```

---

# 💎 Step 3: Gold Layer – Business Transformation

A second PySpark notebook named **Gold_Notebook** was created to perform business-level transformations and dimensional modeling.

---

## 📊 Business Metrics Created

- ROI Percentage
- Profit / Loss
- Profit Margin %
- Collection per Crore
- Worldwide Collection Rank
- IMDb Rating Rank

---

## 🗂️ Dimension Tables

The following dimension tables were created:

- 📅 Date Dimension
- 🎬 Director Dimension
- 📺 OTT Platform Dimension
- 👩 Lead Actress Dimension
- 🎥 Industry Dimension
- 🎭 Genre Dimension

---

## 📈 Fact Table

A centralized **Fact Table** was created by joining surrogate keys from all dimension tables.

---

## 🔑 Surrogate Keys

Surrogate keys were implemented to:

- Improve Join Performance
- Maintain Dimensional Relationships
- Support Future Slowly Changing Dimensions (SCD)

---

### Gold Layer Output

```
Gold.fact_cinema

Gold.dim_date

Gold.dim_director

Gold.dim_ott

Gold.dim_lead_actress

Gold.dim_industry

Gold.dim_genre
```

---

### Performance Optimization

```sql
OPTIMIZE Gold.fact_cinema;
```

---

# 🧠 Step 4: Semantic Model

A Semantic Model was created using all Gold layer Fact and Dimension tables.

Relationships were established using surrogate keys to build a Star Schema.

---

## 📐 DAX Measures

### Average IMDb Rating

```DAX
Avg IMDb =
AVERAGE(fact_cinema[IMDb_Rating])
```

### Average ROI

```DAX
Avg ROI % =
FORMAT(
AVERAGE(fact_cinema[ROI_in_%])/100,
"0.00%"
)
```

### Hit Ratio

```DAX
Hit Ratio % =
FORMAT(
DIVIDE(
SUM(fact_cinema[Is_Hit]),
COUNTROWS(fact_cinema),
0
),
"0.00%"
)
```

### India Gross Collection

```DAX
India Gross Collection (Cr) =
"₹ " &
SUM(fact_cinema[India_Gross_Collection]) &
" Cr"
```

### Worldwide Collection

```DAX
Total WW Collection (Cr) =
"₹ " &
SUM(fact_cinema[Worldwide_Collection_in_Crores]) &
" Cr"
```

![image alt](https://github.com/sachindav111/Indian_Box_Office_Collection__2014_2024/blob/78cfdfd053f36e3178d7331409254001bfe02866/images/Star%20schema%20with%20Dax%20mesures.png)

---

# 📊 Step 5: Power BI Dashboard

The dashboard was connected directly to the Semantic Model.

### Visualizations

- 📌 KPI Cards
- 📊 Bar Charts
- 📈 Line Charts
- 🎛️ Slicers
- 📉 Trend Analysis

### Business Insights

- Worldwide Collections
- IMDb Ratings
- ROI Trends
- Director Performance
- Lead Actress Performance
- Industry-wise Collections
- Genre Analysis
- OTT Platform Analysis

---

![image alt](https://github.com/sachindav111/Indian_Box_Office_Collection__2014_2024/blob/78cfdfd053f36e3178d7331409254001bfe02866/images/PowerBI%20Dashboard.png)


# ⚙️ Step 6: Pipeline Orchestration

A master orchestration pipeline automates the complete workflow.

### Activities

### 🚀 Invoke Pipeline

Executes

```
FullLoad_Pipeline
```

---

### 📓 Notebook Activity

Runs

```
Silver_Notebook
```

---

### 📓 Notebook Activity

Runs

```
Gold_Notebook
```

---

### 🔄 Refresh SQL Endpoint

Refreshes the Lakehouse SQL Endpoint.

---

### 🔄 Semantic Model Refresh

Refreshes

```
SM_Indian_Movies
```

---

### 📧 Office 365 Outlook

Sends email notifications for

- Pipeline Success
- Pipeline Failure

---

# 📁 Project Structure

```text
Indian-Cinema-Analytics
│
├── 📂 Bronze Layer
│   └── indiancinema_2014_2024
│
├── 📂 Silver Layer
│   └── silver_indiancinematable
│
├── 📂 Gold Layer
│   ├── fact_cinema
│   ├── dim_date
│   ├── dim_director
│   ├── dim_ott
│   ├── dim_lead_actress
│   ├── dim_industry
│   └── dim_genre
│
├── 📂 Pipelines
│   ├── FullLoad_Pipeline
│   └── Orchestration_Pipeline
│
├── 📂 Notebooks
│   ├── Silver_Notebook
│   └── Gold_Notebook
│
├── 📂 Semantic Model
│
└── 📂 Power BI Dashboard
```

---

# ✨ Key Features

- ✅ End-to-End Microsoft Fabric Project
- ✅ Medallion Architecture
- ✅ Dynamic File Ingestion
- ✅ Lakehouse Implementation
- ✅ Delta Lake Storage
- ✅ PySpark Transformations
- ✅ Data Cleansing & Validation
- ✅ Business Metric Generation
- ✅ Star Schema Modeling
- ✅ Surrogate Key Implementation
- ✅ Semantic Model
- ✅ DAX Measures
- ✅ Interactive Power BI Dashboard
- ✅ Automated Pipeline Orchestration
- ✅ SQL Endpoint Refresh
- ✅ Email Notifications
- ✅ Performance Optimization using OPTIMIZE & V-Order

---

# 🎯 Learning Outcomes

This project demonstrates hands-on experience with:

- Microsoft Fabric
- Lakehouse Architecture
- Data Factory Pipelines
- Dynamic File Processing
- PySpark
- Delta Lake
- Data Quality Validation
- Medallion Architecture
- Star Schema Design
- Dimensional Modeling
- Semantic Modeling
- DAX
- Power BI
- Pipeline Automation
- Performance Optimization

---

# 🚀 Conclusion

This project showcases a complete **Microsoft Fabric Data Engineering solution** that follows industry best practices.

It covers the entire data lifecycle—from ingesting raw CSV files into the Bronze layer, cleansing and validating data in the Silver layer, building Fact and Dimension tables in the Gold layer, creating a Semantic Model for analytical reporting, and delivering interactive Power BI dashboards.

The complete workflow is orchestrated using Microsoft Fabric pipelines, making the solution scalable, maintainable, automated, and production-ready.