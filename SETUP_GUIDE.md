# Complete Setup Guide - Shoe Inventory System

## 📋 Sheet Structure Overview

Create 4 sheets in your Excel workbook:

1. **Inventory** - Stock management
2. **Sales** - Transaction records
3. **Dashboard** - View-only metrics
4. **Settings** - Configuration values

---

## Sheet 1: INVENTORY SHEET

### Column Setup

| Col | Header | Type | Example |
|-----|--------|------|---------|
| A | Shoe ID | Text | SH001 |
| B | Brand | Text | Nike |
| C | Model | Text | Air Max |
| D | Type | Text | Sneaker |
| E | Size | Number | 42 |
| F | Initial Qty | Number | 50 |
| G | Current Qty | Formula | Auto-calculates |
| H | Buy Price | Currency | $50.00 |
| I | Sell Price | Currency | $120.00 |
| J | Min Stock | Number | 5 |
| K | Date Added | Date | 2026-01-15 |
| L | Days Stock | Formula | Auto-calculates |
| M | Status | Formula | Active/Low/Dead |

---

## Sheet 2: SALES SHEET

### Column Setup

| Col | Header | Type | Example |
|-----|--------|------|---------|
| A | Sale ID | Text | SALE001 |
| B | Date | Date | 2026-04-13 |
| C | Shoe ID | Text | SH001 |
| D | Qty Sold | Number | 2 |
| E | Price/Unit | Currency | $120.00 |
| F | Total Sale | Formula | Auto-calculates |
| G | Profit | Formula | Auto-calculates |

---

## Sheet 3: DASHBOARD

This is your main viewing sheet. Add these labels and cells:

| Cell | Label | Cell | Formula |
|------|-------|------|---------|
| A1 | TODAY'S SALES | B1 | =SUMIF(Sales!$B$2:$B$1000,TODAY(),Sales!$D$2:$D$1000) |
| A2 | TODAY'S PROFIT | B2 | =SUMIF(Sales!$B$2:$B$1000,TODAY(),Sales!$G$2:$G$1000) |
| A4 | THIS WEEK SALES | B4 | =SUMIFS(Sales!$D$2:$D$1000,Sales!$B$2:$B$1000,">="&TODAY()-7,Sales!$B$2:$B$1000,"<="&TODAY()) |
| A5 | THIS WEEK PROFIT | B5 | =SUMIFS(Sales!$G$2:$G$1000,Sales!$B$2:$B$1000,">="&TODAY()-7,Sales!$B$2:$B$1000,"<="&TODAY()) |
| A7 | THIS MONTH SALES | B7 | =SUMIFS(Sales!$D$2:$D$1000,Sales!$B$2:$B$1000,">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1),Sales!$B$2:$B$1000,"<="&TODAY()) |
| A8 | THIS MONTH PROFIT | B8 | =SUMIFS(Sales!$G$2:$G$1000,Sales!$B$2:$B$1000,">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1),Sales!$B$2:$B$1000,"<="&TODAY()) |
| A10 | TOTAL INVENTORY | B10 | =SUM(Inventory!$G$2:$G$1000) |
| A11 | LOW STOCK ALERT | B11 | =COUNTIF(Inventory!$M$2:$M$1000,"LOW STOCK") |
| A12 | DEAD STOCK ALERT | B12 | =COUNTIF(Inventory!$M$2:$M$1000,"DEAD STOCK") |
| A13 | TARGET STATUS | B13 | =IF(B1>=$Settings!$C$1,"✅ ACHIEVED","❌ NOT ACHIEVED") |

---

## Sheet 4: SETTINGS

Simple configuration sheet.

| Cell | Label | Value |
|------|-------|-------|
| A1 | Daily Sales Target | 100 |
| B1 | (change this number) | |
| A2 | Dead Stock Days | 30 |
| B2 | (change this number) | |

---

## IMPORTANT FORMULAS TO COPY

### For Inventory Sheet Column G (Current Quantity)
**Copy this into cell G2, then drag down:**
