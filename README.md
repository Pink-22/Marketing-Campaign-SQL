# 📊 Marketing Campaign Data Segmentation – SQL Analysis Project

A SQL + Python project simulating a real-world **email marketing database** — built to demonstrate data pull, audience segmentation, GDPR compliance, and campaign analytics skills relevant to a Data Analyst / CRM Analyst role.

---

## 🎯 What This Project Does

| Feature | Description |
|---|---|
| Database Design | Relational schema with 5 tables (customers, campaigns, responses, subscriptions, lead scores) |
| Audience Segmentation | SQL queries to segment customers by geography, tier, engagement, and GDPR status |
| Campaign Analytics | Open rate, click rate, conversion rate, unsubscribe rate per campaign |
| GDPR Compliance | Flags opted-out and non-consented contacts before any data pull |
| Excel Export | Python script exports all segments to a formatted multi-sheet Excel report |

---

## 🛠️ Tech Stack

- **MySQL** — schema design, query writing, data analysis
- **Python** — data export scripting
- **Pandas** — query result handling
- **openpyxl** — Excel report generation
- **mysql-connector-python** — DB connection

---

## 📁 Project Structure

```
Marketing-Campaign-SQL/
│
├── sql/
│   ├── 01_schema.sql          # Database + table creation
│   ├── 02_sample_data.sql     # Sample customer, campaign, response data
│   └── 03_analysis_queries.sql # 8 segmentation & analytics queries
│
├── export_to_excel.py         # Python script: runs queries → exports Excel
├── requirements.txt
└── README.md
```

---

## 🔍 SQL Queries Included

1. **Contactable Audience Pull** — GDPR-consented, subscribed, high-engagement customers
2. **Segmentation by Country & Tier** — audience breakdown for geo-targeting
3. **Campaign Performance Summary** — open rate, click rate, conversion rate
4. **Re-engagement List** — customers inactive for 90+ days
5. **GDPR Compliance Audit** — flag do-not-contact records
6. **Premium Audience Segment** — high-value list for targeted campaigns
7. **Unsubscribe Rate Alert** — campaigns with >5% opt-out (data quality flag)
8. **Monthly Subscriber Growth** — list growth trend for stakeholder reporting

---

## ⚙️ How to Run

### 1. Set up the database
```bash
mysql -u root -p < sql/01_schema.sql
mysql -u root -p < sql/02_sample_data.sql
```

### 2. Run analysis queries
Open `sql/03_analysis_queries.sql` in MySQL Workbench or any SQL client and execute.

### 3. Export to Excel
```bash
pip install -r requirements.txt
python export_to_excel.py
```
Excel file is saved in `excel_output/` folder.

---

## 📸 Screenshots

> *(Add screenshots of MySQL Workbench query results and Excel output here)*

---

## 👩‍💻 Author

**Pooja Honnavar**  
MSc Computer Science — Karnataka University  
[GitHub](https://github.com/Pink-22) | [LinkedIn](https://linkedin.com/in/pooja-honnavar-727326216)
