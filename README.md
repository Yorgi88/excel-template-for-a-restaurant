# Chicken 'n' Co — Restaurant Sales Tracker (Excel Template)

## 📌 Project Overview
A fully functional Excel template designed for a restaurant business to track daily sales, manage inventory (opening/closing stock), and analyze product performance over a 7-day week. Built with a focus on data integrity, automated workflows, and visual reporting.

## 🎯 Purpose
This template helps restaurant owners:
- Track daily sales and revenue
- Automate opening/closing stock calculations
- Analyze product performance across the week
- Identify "Strong Market Fit" vs "Cash Cow" products
- Make data-driven decisions on inventory and pricing

## 🛠️ Tools Used
| Tool | Purpose |
|------|---------|
| Microsoft Excel | Template design, formulas, charts, protection |
| Named Ranges | Cross-sheet data linking |
| INDIRECT & CHOOSE | Dynamic sheet references |
| Data Validation | Locked headers and formula cells |



## 🧩 Template Components

### 1. Header & Branding
- **Header:** "Chicken 'n' More" merged across A1:Z1
- **Formatting:** Calibri, bold, custom fill color
- **Method:** `Home → Merge & Center`

### 2. Daily Sales Sheets (Day One – Day Seven)
Each day sheet contains:
- Product columns (Meat Pie, Doughnut, Chicken Pie, etc.)
- Opening Stock, Sold, Closing Stock
- Total Revenue per day

**Automated Workflow:**
- Day One's closing stock feeds into Day Two's opening stock
- Linked via `=Day Four!B6` style references
- Revenue recorded in cell `B9` on each day sheet

### 3. Analysis Sheet
The final sheet aggregates all 7 days into a single view.

**Key Formula — Daily Revenue Extraction:**
```excel
=INDIRECT("'Day " & CHOOSE(ROW(A3)-1, "One", "Two", "Three", "Four", "Five", "Six", "Seven") & "'!B9")
```


## 🖼️ Screenshots

### 1. Template Overview
![Template Overview](images/chicken%20co%20day%204.PNG)
*Full view of the Chicken 'n' More daily sales tracker*

---

### 2. Product Analysis
![Product Analysis](images/product%20analysis.PNG)
*Weekly product performance breakdown with totals per product*

---

### 3. Daily Revenue Review
![Daily Revenue Review](images/daily%20revenue.PNG)
*Revenue extracted from all 7 day sheets into a single view*

---

### 4. Product Performance Charts

<table>
  <tr>
    <td width="50%"><img src="images/high demand.PNG" alt="High Demand Products" width="100%"/></td>
    <td width="50%"><img src="images/cash cows.PNG" alt="Cash Cow Products" width="100%"/></td>
  </tr>
  <tr>
    <td align="center"><b>High Demand Products</b><br/><i>High volume, low price (e.g., Doughnuts)</i></td>
    <td align="center"><b>Cash Cows</b><br/><i>Low volume, high revenue (e.g., L & Z Yoghurt)</i></td>
  </tr>
</table>


### 5. 7-day analysis 
![Weekly Review](images/weekly%20analysis.PNG)
*Out of the entire 7-day operation, the best sales recorded was in day 4 -- over #1.3 million*