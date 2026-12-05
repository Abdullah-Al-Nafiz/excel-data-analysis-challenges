# Excel Data Analysis Challenges: Sales & HR Analytics

Five hands-on Excel challenges from the exam week of the **AI Driven Data Analytics Career Track** at [Ostad](https://ostad.app). They start with core logical and lookup formulas and end with analyzing two real-world-style datasets:
- **14,000+ FMCG sales delivery records**
- **1,470 HR employee records**

📥 **[Download the workbook](excel-data-analysis-challenges.xlsx)**

| Challenge | Focus | Key Excel skills |
|---|---|---|
| 1 | Sales target and commission logic | `IF` |
| 2 | Counting values and blanks | `COUNT`, `COUNTBLANK`, `COUNTIF` |
| 3 | Conditional totals | `SUMIF` |
| 4 | FMCG sales report (Dataset 1, 14,026 rows) | **PivotTables**, filters |
| 5 | HR workforce analysis (Dataset 2, 1,470 rows) | `COUNTIFS`, `AVERAGEIFS`, structured references |

---

## Challenge 1: Target achievement and commission (`IF`)
- Flag each salesperson as **Achieved / Not Achieved** against a target of 120.
- Give a **10% commission** only when sales are above target.

```excel
=IF(F3>E3,"Achieved","Not Achieved")
=IF(F12>E12,0.1,0)
```
![Challenge 1](images/challenge-1.png)

## Challenge 2: Counting functions
Count numbers, count blank cells, and count how many times the value 10 appears, using `COUNT`, `COUNTBLANK` and `COUNTIF(range,10)`.

![Challenge 2](images/challenge-2.png)

## Challenge 3: Conditional sums (`SUMIF`)
- Total sales for **month 12** → `=SUMIF(D3:D19,G4,E3:E19)` → **600**
- Total sales for **Tesla** → `=SUMIF(B3:B19,J4,E3:E19)` → **320**

The criteria come from input cells (`G4`, `J4`), so the result updates when you type a different month or company.

![Challenge 3](images/challenge-3.png)

---

## Challenge 4: FMCG sales delivery report (PivotTables)
**Dataset:** 14,026 delivery records from a food and beverage distributor across Bangladesh. Columns include date, region, area, territory, dealer, sales rep, route, outlet, category, brand and delivered amount (trade price).

| # | Question | Answer |
|---|---|---|
| 1 | Delivered amount by **territory** | 26 territories. Top: **Cumilla** (Tk 0.80M), then Dampara, Feni, Dewanhat |
| 2 | Delivered amount by **category** | **Milk = Tk 6.96M (74%)** of Tk 9.36M total |
| 3 | Delivered amount by **brand** | **DIPLOMA = Tk 5.57M (59%)**, then Happy Cow (Tk 1.17M) |
| 4 | **DIPLOMA brand only**, by territory | Pivot filtered on brand. Top: Cumilla (Tk 0.61M), Feni, Shantinagar |

> **Insight:** The business depends heavily on one category (milk) and one brand (DIPLOMA). That's a concentration risk, and also a sign of where growth effort is paying off.

![Challenge 4](images/challenge-4.png)

---

## Challenge 5: HR workforce analysis
**Dataset:** 1,470 employee records (age, department, education, gender, job satisfaction, work-life balance, salary, employment type, tenure, attrition). The data is formatted as an Excel Table named `Dataset`, so formulas use readable structured references.

```excel
Current employees         =COUNTIF(Dataset[Attrition],"No")
By gender                 =COUNTIFS(Dataset[Attrition],"No",Dataset[Gender],D8)
Avg salary by hire month  =ROUND(AVERAGEIFS(Dataset[Salary],Dataset[Month],ROWS($E$27:E27)),0)
Salary by tenure & type   =ROUND(AVERAGEIFS(Dataset[Salary],
                              Dataset[YearsAtCompany Group],"*"&$D40,
                              Dataset[EmploymentType],E$39),0)
```
The `ROWS($E$27:E27)` trick produces month numbers 1–12 as the formula is copied down. The `"*"&` wildcard matches grouped tenure labels.

| # | Question | Answer |
|---|---|---|
| 1 | Current employees | **1,233** (237 have left, 16% attrition) |
| 2 | Total salary paid | **9,559,309** |
| 3 | Current employees by gender | Male 732 · Female 501 |
| 4 | Education level | Bachelor 473 · Master 340 · College 238 · Below College 139 · Doctor 43 |
| 5 | Job satisfaction | Very High 407 · High 369 · Medium 234 · **Low 223** |
| 6 | Work-life balance | Better 766 · Good 286 · Best 126 · **Bad 55** |
| 7 | Monthly salary trend | Average salary rises from ~6,100 (Jan) to a **peak of ~6,900 in Oct** |
| 8 | Salary by years at company (full-time vs contractor) | Grows from ~3,900 (<1 yr) to **~13,100** (15+ yrs, full-time) |
| 9 | Salary by total working years and gender | Very similar for men and women at each experience level. No clear gender pay gap |

> **Insight:** About **37% of current staff report low or medium job satisfaction** (457 of 1,233). With 16% attrition, satisfaction is the area for HR to focus on first.

![Challenge 5](images/challenge-5.png)

---

## Skills demonstrated
`IF` · `COUNT / COUNTIF / COUNTIFS / COUNTBLANK` · `SUMIF` · `AVERAGEIFS` · `ROUND` · `Excel Tables & structured references` · `Wildcards in criteria` · `PivotTables` · `Business interpretation of results`

## Data note
Both datasets were provided by the course for training purposes.

---
*Author: **Abdullah Al Nafiz**, BBA (MIS), BRAC University*
