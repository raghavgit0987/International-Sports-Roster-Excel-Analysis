# 🏅 International Sports Roster Standardization & Reporting (Microsoft Excel)

## 📌 Project Overview
This project systematizes an international sports membership roster for **XYZ Co. Pvt. Ltd.** using **Microsoft Excel**. The workflow transforms raw multi-country athlete nominations into a standardized database, builds cross-tabulated summary analytics, and generates an interactive executive report.

---

## 🛠️ Excel Skills & Techniques Demonstrated
* **Dynamic Lookups:** Used `INDEX-MATCH` / `VLOOKUP` / `XLOOKUP` across reference sheets (`LOCATION` and `SPORT`) to map country names, spoken languages, and indoor/outdoor sport venues.
* **Text & Conditional Logic:** Combined `UPPER`, `LOWER`, `TRIM`, `CONCAT`/`&`, and `IF` logic to standardize athlete full names and generate domain-specific corporate email addresses (`.org` for English speakers, `.com` for others).
* **Custom Number Formatting:** Applied conditional number formats (`[<100000]0.00" k";0.0" k"`, `"000"`, `dd mmm' yyyy`, `0.0" kg"`) to display IDs, dates, weights, and scaled salaries without altering underlying numeric values.
* **Pivot Tables & Formula-Based Cross-Tabs:** Built dynamic Pivot Tables alongside `COUNTIFS` summary matrices to track athlete participation by country, gender, and venue type.

---

## 📊 Key Stages Completed
1. **Stage 1 — Data Cleaning & Standardization (`SPORTSMEN` Sheet):**
   * Standardized full names (`PREFIX FIRSTNAME LASTNAME` in uppercase) and formatted 3-digit Member IDs (`001`–`050`).
   * Mapped Country Names, Languages, and Sport Locations from lookup tables and automated corporate email generation.
   * Formatted birthdates (`dd mmm' yyyy`), body weights (`kg`), and conditional salary tiers in thousands (`k`).
2. **Stage 2 — Cross-Tabulation Analysis (`ANALYSIS` Sheet):**
   * Built a country-by-gender breakdown using both a **Pivot Table** and a dynamic **`COUNTIFS` summary matrix** (using Remove Duplicates + Transpose).
3. **Stage 3 — Executive Reporting (`REPORT` Sheet):**
   * Created a tabular **Pivot Table report** grouped by **Year of Birth**, featuring full athlete profiles and a top-level **Sport Location** filter (`INDOOR` vs. `OUTDOOR`).

---

## 📸 Dashboard & Workbook Preview
<img width="1896" height="897" alt="image" src="https://github.com/user-attachments/assets/d71d5c20-0ee1-49a6-84d1-bd65ced70173" />
<img width="900" height="516" alt="image" src="https://github.com/user-attachments/assets/98292606-fcbb-4895-9b1c-dc33d658d2de" />



