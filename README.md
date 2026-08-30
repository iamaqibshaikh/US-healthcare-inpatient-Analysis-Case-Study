# 🏥 US Healthcare Inpatient & Billing Operations Analytics

## 📌 Executive Summary
Analyzed 10,000+ patient admission records across 100 US hospitals to evaluate operational capacity, billing distribution, length of stay (LOS), and patient clinical demographics. Using **Advanced Excel, Power Query, Dynamic Array Formulas, and Pivot Tables**, data inconsistencies were cleaned and an interactive executive reporting dashboard was built.

---

## 🛠️ Data Cleaning & Pipeline (Power Query & Excel Formulas)

| Feature / Column | Inconsistency Identified | Cleaning & Transformation Applied | Tool / Method Used |
| :--- | :--- | :--- | :--- |
| **Age** | 158 string errors (`8I` instead of `81`) | Applied text replace & converted data type to Integer | Power Query / `REPLACE` |
| **Gender** | Categorical errors (`M`, `F`, `Fe`, `Ma`) | Standardized categories into `Male` & `Female` | Power Query Transformation |
| **Admission Type** | Abbreviated values (`Emer` instead of `Emergency`) | Categorical mapping & conditional cleanup | Power Query Conditional Column |
| **Billing Amount** | Text formatting & spaces | Cleaned space characters, formatted as Currency (`USD`) | Power Query Data Type Mapping |
| **Derived Metrics** | Missing length of stay & time buckets | Calculated `Admitted Days = [Discharge Date] - [Date of Admission]` | Dynamic Excel Formulas |
| **Age Bucketing** | Unstructured ages | Segmented into `Young`, `Middle`, `Old`, `Very Old` | `IFS` & Range Lookup Formulas |

---

## 📊 Key Analytical Insights

### 1. Financial & Billing Overview
* **Average Billing per Admission:** **~$23,000** per patient across 100 hospitals.
* **Gender Spend Neutrality:** Average billing amount between Male and Female patients showed negligible variance (~$23k average for both).

### 2. Operational & Seasonal Trends
* **Peak Admission Months:** **October** experienced the highest admission volume, whereas **February** recorded the lowest inpatient intake.
* **Weekly Load Distribution:** The **first 4 days of the week (Monday–Thursday)** accounted for over **60% of total hospital admissions**, creating operational bottlenecks early in the week compared to weekends.

### 3. Clinical & Disease Demographics
* **Prevalent Conditions:** **Hypertension, Cancer, and Obesity** represented the top primary medical conditions among admitted patients.
* **Length of Stay (LOS):** The majority of emergency admissions fell into the **7-day to 14-day length of stay buckets**.

---

## 📸 Executive Dashboard & Screenshots

<details>
<summary><b>🔍 Click to View: Inpatient Performance & Billing Analytics Dashboard</b></summary>
<br>
<img width="1340" height="723" alt="USCasestudydashboard" src="https://github.com/user-attachments/assets/57d68c72-384c-49c5-99e6-3819ba46329e" />
<img width="1301" height="708" alt="USCasestudydashboard2" src="https://github.com/user-attachments/assets/237d9274-2aaa-47ea-aef2-5ce2fe8f842f" />

</details>

---

## 🧰 Tech Stack
* **Core Analytics Engine:** Advanced Excel (Pivot Tables, Pivot Charts, Slicers)
* **ETL & Data Cleaning:** Power Query (M-Code transformations)
* **Formulas Used:** `VLOOKUP`, `XLOOKUP`, `IFS`, `INDEX/MATCH`, `DATEDIF`, `COUNTIFS`, `AVERAGEIFS`
