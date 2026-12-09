# 🎨 Project 1: Fernwood Art Center – Enrollment Totals

![Excel](https://img.shields.io/badge/Tool-Microsoft%20Excel-217346?style=flat-square&logo=microsoftexcel&logoColor=white) ![Level](https://img.shields.io/badge/Level-Beginner-blue?style=flat-square)

## 📌 Objective
Calculate the **session fee for members** (after the member discount) and the **total fees collected** for each adult class in Session 2, then format and set up the worksheet for printing.

## 📁 Files
| File | Description |
|---|---|
| [`Fernwood_Art_Center_Enrollment.xlsx`](Fernwood_Art_Center_Enrollment.xlsx) | Completed workbook (sheets: **Session 2** and **Copy**) |
| [`Instructions_Q1.pdf`](Instructions_Q1.pdf) | Official 16-step instruction sheet |

## 🧮 Formulas Used
| Cell | Formula | Purpose |
|---|---|---|
| `E9` | `=PRODUCT(D9-(D9*C9))` | Member fee after the member discount (copied down) |
| `H9` | `=SUM(D9*F9,E9*G9)` | Total fees = non-member fees + member fees (copied down) |

## ✅ What Was Done (16 steps in short)
| Steps | Task |
|---|---|
| 2–4 | Column width, centered and wrapped labels, merged & centered *Total Fees Collected* |
| 5–6 | Member fee and total fee formulas, copied down |
| 7 | Changed a fee value and inserted a new row |
| 8–9 | Percent style for discounts, Accounting style for fees |
| 10–11 | Outside borders, dark green fill with white font on the total label |
| 12–14 | Page setup: centered horizontally, landscape, footer with company name and today's date |
| 15 | Copied the worksheet to the end and renamed it **Copy** |
| 16 | Printing of gridlines and headings turned on |

## 📊 Result
Total fees collected across the four classes = **10,005**. *Black & White Photography* brings in the most (**3,920**).

## 🛠️ Skills Demonstrated
`Relative references` · `Basic formulas` · `Number formatting` · `Merge & Center` · `Page setup` · `Headers & footers` · `Worksheet management`

[⬅ Back to all projects](../README.md)
