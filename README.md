# Excel Sales Analysis

## Project Overview
This project is created using Microsoft Excel to practice basic and conditional Excel formulas. The dataset contains employee sales, targets, departments, and ratings.

## Dataset

| Employee | Department | Sales | Target | Rating |
|---|---|---:|---:|---:|
| Anu | HR | 15000 | 12000 | 85 |
| Glory | IT | 25000 | 20000 | 95 |
| Rahul | Sales | 10000 | 15000 | 65 |
| Sneha | IT | 30000 | 25000 | 90 |
| Amal | HR | 18000 | 16000 | 75 |
| Neha | Sales | 22000 | 20000 | 80 |
| Arun | IT | 35000 | 30000 | 98 |
| Meera | HR | 12000 | 15000 | 60 |
| John | Sales | 28000 | 25000 | 88 |
| Diya | IT | Blank | 22000 | 92 |

## Excel Formulas Used

| Calculation | Formula | Result |
|---|---|---:|
| Total Sales | `=SUM(C2:C11)` | 220000 |
| Average Sales | `=AVERAGE(C2:C11)` | 24444.44 |
| Maximum Sale | `=MAX(C2:C11)` | 35000 |
| Minimum Sale | `=MIN(C2:C11)` | 10000 |
| Count Sales | `=COUNT(C2:C11)` | 9 |
| Count Names | `=COUNTA(A2:A11)` | 10 |
| Count IT | `=COUNTIF(B2:B11,"IT")` | 4 |
| HR Sales | `=SUMIF(B2:B11,"HR",C2:C11)` | 45000 |
| IT Rating Above 90 | `=COUNTIFS(B2:B11,"IT",E2:E11,">90")` | 3 |
| IT Sales with Target Above 20000 | `=SUMIFS(C2:C11,B2:B11,"IT",D2:D11,">20000")` | 65000 |

## Key Findings

- Total sales are 220000.
- Average sales are 24444.44.
- Arun has the highest sales of 35000.
- IT department has the highest sales of 90000.
- There are 4 employees in the IT department.
- 9 sales values are available in the dataset.

## Tools Used
- Microsoft Excel
- Excel formulas and functions

## Learning Outcomes
- Practiced basic Excel formulas.
- Learned conditional calculations using COUNTIF, SUMIF, COUNTIFS, and SUMIFS.
- Practiced analysing employee sales performance.
- Improved data analysis skills.

## Conclusion
This mini project helped me understand how Excel formulas can be used to calculate sales, compare targets, and analyse employee performance.
