# SmartGST Invoice System (Excel Workbook + Generator)

A dynamic, multi-sheet **GST Tax Invoice & Business Billing Workbook** (`SmartGST_Invoice_System.xlsx`) built for BBA / Accounting / SMB Finance workflows.

## Workbook Architecture (4 Connected Sheets)
1. **`Invoice` (Print-Ready Tax Invoice):**
   - Client selection dropdown (`C9`) auto-populates **Buyer GSTIN, State, Client ID, and Billing Address** using `INDEX/MATCH`.
   - Automatic **Intra-State vs. Inter-State Tax Logic**: compares Seller State (`C6`) with Buyer State (`C11`) to auto-split GST 50/50 into **CGST + SGST** (same state) or **IGST** (inter-state).
   - 12-row line item table with **Product Dropdowns** (`B15:B26`) that auto-fetch **HSN/SAC, Unit Price, and GST %**, plus quantity, discount %, round-off, and dynamic payment status (`PAID IN FULL` / `PAYMENT DUE` / `OVERDUE`).
2. **`Products` (Master SKU & Pricing Catalog):**
   - 10 sample SKUs with HSN/SAC codes, unit prices, GST slabs (5%, 12%, 18%), cost prices, live **Gross Margin %** formulas, and stock counts.
3. **`Customers` (Client Master Database):**
   - 6 sample fictional clients across Arunachal Pradesh, Delhi, Maharashtra, and Karnataka to test CGST+SGST vs. IGST switching.
4. **`Sales_Register` (Receivables & Revenue Dashboard):**
   - Automated invoice log with `SUM`, `SUMIF`, `COUNTIF` KPIs: Total Sales, Total Collected, Pending Receivables, Total GST, Collection Rate %, and Paid Invoices count.

## Regenerating the Workbook
```bash
npm install
node build_invoice_workbook.js
```
