# 📦 Triage — FMCG Inventory Management System (Excel)   

A formula-based inventory tracking and health-monitoring system built entirely in Excel. Instead of manually watching stock levels across dozens of SKUs, this workbook automatically pulls Stock In/Out records, calculates live stock levels, and flags every product as Healthy, Reorder Now, Overstocked, or Dead Stock — all without a single manual calculation.    

---

## 📌 Project Overview   

Small FMCG (Fast-Moving Consumer Goods) businesses juggle hundreds of products moving in and out daily, and the real challenge isn't recording transactions — it's knowing, at a glance, *which products actually need attention right now*. A product sitting at 300 units isn't automatically "fine," and a product at 10 units isn't automatically "urgent" — it depends on its own reorder threshold and how recently it's been selling.   

This project simulates a lightweight triage system for that exact problem: it ingests raw stock movement logs and turns them into a live, self-updating dashboard that separates "needs action" from "safe to ignore" — using nothing but Excel formulas.   

---

## 🗂️ 5-Sheet Architecture   

This project is built as a connected, single-source-of-truth system across five sheets — each with a distinct responsibility, moving from raw master data to actionable insight.   

### Sheet 1 — Products   
![Products](01%20-%20Products.png)   

The master product catalog — 116 FMCG products, each with:   

- Product ID, Product Name, Category, Unit   
- **Reorder Threshold** — the minimum stock level before a product needs restocking   
- **Dead Stock Days** — how many days without a sale before a product is considered stale   
- Unit Price and Supplier   

Every other sheet references this table by Product ID, so updating a threshold or supplier here automatically ripples through the entire workbook.   

---

### Sheet 2 — Stock In   
![Stock In](02%20-%20Stock%20In.png)  

A transaction log of every restock event — 781 records covering Stock In ID, Date, Product ID, Product Name, Quantity In, and Remarks (e.g. *"Urgent restock," "Bulk purchase," "Seasonal stock"*).   

---

### Sheet 3 — Stock Out   
![Stock Out](03%20-%20Stock%20Out.png)  

A transaction log of every outgoing movement — 313 records covering Stock Out ID, Date, Product ID, Product Name, Quantity Out, and Remarks (e.g. *"Wholesale order," "Walk-in sale," "Promotional sale"*).   

Both Stock In and Stock Out are structured as raw, chronological logs — no calculations happen here. They exist purely to feed the sheets downstream.   

---

### Sheet 4 — Current Inventory   
![Current Inventory](04%20-%20Current%20Inventory.png)  

The calculation layer that turns two separate transaction logs into one live stock position per product:   

- **`XLOOKUP`** pulls Product Name, Category, Unit, Reorder Threshold, and Unit Price from the Products sheet   
- **`SUMIFS`** totals every Stock In and Stock Out entry per Product ID:   
  ```
  Total Stock In  = SUMIFS(tblStockIn[Quantity In], tblStockIn[Product ID], A2)   
  Total Stock Out = SUMIFS(tbl_Stock_Out[Quantity Out], tbl_Stock_Out[Product ID], A2)   
  Current Stock   = Total Stock In − Total Stock Out    
  ```
- Every product's live stock level is recalculated instantly as new rows are added to Stock In or Stock Out   

---

### Sheet 5 — Inventory Health   
![Inventory Health](05%20-%20Inventory%20Health.jpg)   

The decision layer — the sheet a manager would actually check every morning. It classifies every product into one of four color-coded health statuses using a single nested formula:   

```
=IF(TODAY()-LastStockOutDate > DeadStockDays, "⚫ Dead Stock",
  IF(CurrentStock <= ReorderThreshold, "🔴 Reorder Now",
    IF(CurrentStock > ReorderThreshold*3, "🟡 Overstocked",
      "🟢 Healthy")))   
```

- **⚫ Dead Stock** — hasn't sold in longer than its own Dead Stock Days threshold, regardless of how much stock remains   
- **🔴 Reorder Now** — current stock has dropped to or below its reorder threshold   
- **🟡 Overstocked** — current stock is more than 3× its reorder threshold   
- **🟢 Healthy** — everything else   

Key formulas used to build this:
- **`MAXIFS`** finds each product's most recent Stock Out date, which powers the dead-stock check   
- **`XLOOKUP`** (cross-sheet, into Current Inventory) pulls the live stock figure calculated one sheet earlier   
- **`TODAY()`** keeps the dead-stock calculation self-updating day after day, with no manual refresh   
- Status labels are paired with **Conditional Formatting** so the sheet is scannable by color alone, not just text   

---

## 🧮 Sample Result Walkthrough   

Looking at a slice of the Beverages category on the Inventory Health sheet:   

| Product | Current Stock | Reorder Threshold | Status |
|---|---|---|---|
| Pran UP2 Mango Drink | 16 | 32 | 🔴 Reorder Now |
| Red Bull 250ml | 10 | 44 | 🔴 Reorder Now |
| 7Up 500ml | 20 | 41 | 🔴 Reorder Now |
| RC Cola 500ml | 103 | 36 | 🟢 Healthy |
| Coca-Cola 500ml | 22 | 50 | ⚫ Dead Stock |

Coca-Cola sits below its threshold too, but because it hasn't had a Stock Out logged within its Dead Stock Days window, it's flagged as Dead Stock instead of Reorder Now — the formula's `IF` order deliberately checks staleness *before* checking stock level, since a stale product needs a different action (investigate demand) than a low-stock one (just reorder).   

---

## 🛠️ Excel Skills & Features Used   

| Feature | Purpose |
|---|---|
| `SUMIFS` | Aggregating hundreds of Stock In/Out rows into one live total per product |
| `XLOOKUP` (multi-sheet) | Pulling master data and calculated stock across sheets without VLOOKUP's column-index fragility |
| `MAXIFS` | Finding each product's most recent transaction date for staleness checks |
| Nested `IF` Logic | 4-tier classification (Dead Stock → Reorder Now → Overstocked → Healthy) in a single formula |
| `TODAY()` | Self-updating date math so dead-stock status never goes stale itself |
| Excel Tables (structured references) | `tblProducts`, `tblStockIn`, `tbl_Stock_Out` for readable, resilient formulas |
| Conditional Formatting + Icons | Color/icon-coded health status for at-a-glance triage |

---

## 💡 Key Learnings   

- Designing a pipeline sheet-by-sheet, where raw logs (Stock In/Out) stay untouched and all logic lives downstream in calculation and decision layers   
- Using `SUMIFS` across two separate transaction tables to derive a single live metric (Current Stock) instead of storing it as static data   
- Combining a **quantity-based** rule (reorder threshold) with a **time-based** rule (dead stock days) in one classification, since low stock and no recent sales are different problems that need different responses   
- Ordering nested `IF` conditions deliberately — checking staleness before stock level — so the more urgent/diagnostic flag wins when a product qualifies for more than one status   
- Using structured table references (`tblProducts[...]`) instead of raw cell ranges to keep formulas readable and resistant to breaking when rows are added   
 
---

## 🚀 How to Use   

1. Download the `Triage_FMCG_Inventory_Management_System.xlsx` file   
2. Open it in Microsoft Excel   
3. Add new restocks in the **Stock In** sheet and new sales/dispatches in the **Stock Out** sheet   
4. Check the **Current Inventory** sheet for live stock levels per product   
5. Check the **Inventory Health** sheet each day to see which products need immediate attention   
6. Do not manually edit calculated columns in **Current Inventory** or **Inventory Health** — they update automatically based on Products, Stock In, and Stock Out   

---

## 👤 Author

**Md. Sirajul Islam**
- [linkedin.com/in/md-sirajul-islam57](https://linkedin.com/in/md-sirajul-islam57)   
- [github.com/sirajul-islam5](https://github.com/sirajul-islam5)   

---

## 📄 License   

This project is open source and available under the [MIT License](LICENSE).   

---

> *This is a self-driven project created for learning purposes. It is a formula-based inventory triage tool, not a production-grade warehouse management system.*   
