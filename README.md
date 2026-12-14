# Investors-Status-Analysis-Excel

## Project Overview
This project analyzes investor data in Excel to find the **total number of investors under each status**. The status is identified from the **4th character of the PAN number**.

## Client Requirement
> Give me total number of investors under each status.

## Dataset
- 5,542 raw rows (all data in a single column)
- Fields: Investor Name, PAN Number, City, Investment Type, Investment Amount, Annual Return %
- After removing duplicates: **240 unique investors**

## Steps Followed
1. Split data into columns using **Text to Columns**
2. Cleaned data using **TRIM** and **Remove Duplicates**
3. Extracted the 4th character of PAN using **MID**
4. Mapped each character to its status using **VLOOKUP**
5. Counted investors per status using **COUNTIF**

## Formulas Used
| Purpose | Formula |
|---|---|
| 4th character of PAN | `=MID(B2,4,1)` |
| Status lookup | `=VLOOKUP(G2,'Status Map'!$B$1:$C$11,2,FALSE)` |
| Count per status | `=COUNTIF('Investor Data - clean'!H:H,A3)` |

## Result
| Status | Investors |
|---|---|
| Individual | 17 |
| Company | 25 |
| HUF | 17 |
| Association of Persons (AOP) | 19 |
| Body of Individuals (BOI) | 24 |
| Government Agency | 26 |
| Artificial Juridical Person | 22 |
| Local Authority | 25 |
| Firm | 48 |
| Trust | 17 |
| **Total** | **240** |

## Tools Used
Microsoft Excel (MID, VLOOKUP, COUNTIF, TRIM, Remove Duplicates, Text to Columns)

## Files
- `Investors data - clean xlsx`: Clean data, status mapping and summary
  Investors data - raw .xlsx
