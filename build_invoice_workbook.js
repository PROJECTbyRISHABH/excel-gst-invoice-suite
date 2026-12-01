const path = require('path');
const ExcelJS = require('exceljs');

const CURRENCY_FMT = '₹#,##0.00;(#,##0.00);"-"';
const CURRENCY_INT_FMT = '₹#,##0;(#,##0);"-"';
const PCT_FMT = '0.0%';
const DATE_FMT = 'dd-mmm-yyyy';

const COLORS = {
  navy: 'FF0F172A',
  indigo: 'FF1E293B',
  accent: 'FF10B981',
  accentSoft: 'FFECFDF5',
  blueSoft: 'FFEFF6FF',
  slateSoft: 'FFF8FAFC',
  border: 'FFCBD5E1',
  textDark: 'FF0F172A',
  textMuted: 'FF475569',
  white: 'FFFFFFFF',
  amberSoft: 'FFFEF3C7',
  roseSoft: 'FFFFE4E6'
};

function styleBorder(cell, color = COLORS.border) {
  cell.border = {
    top: { style: 'thin', color: { argb: color } },
    left: { style: 'thin', color: { argb: color } },
    bottom: { style: 'thin', color: { argb: color } },
    right: { style: 'thin', color: { argb: color } }
  };
}

function styleBanner(ws, range, title, subtitle) {
  ws.mergeCells(range);
  const cell = ws.getCell(range.split(':')[0]);
  cell.value = subtitle ? `${title}   —   ${subtitle}` : title;
  cell.font = { name: 'Calibri', size: 15, bold: true, color: { argb: COLORS.white } };
  cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.navy } };
  cell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
}

function styleTableHeader(row) {
  row.height = 24;
  row.eachCell((cell) => {
    cell.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: COLORS.white } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.indigo } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    styleBorder(cell, COLORS.indigo);
  });
}

async function buildWorkbook() {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Monami Enterprise — SmartGST Invoice System';
  wb.created = new Date();
  wb.calcProperties.fullCalcOnLoad = true;

  // =========================================================================
  // 1. CREATE SHEETS (Invoice first for immediate print/billing view)
  // =========================================================================
  const wsInvoice = wb.addWorksheet('Invoice', {
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 1 }
  });
  const wsProducts = wb.addWorksheet('Products');
  const wsCustomers = wb.addWorksheet('Customers');
  const wsRegister = wb.addWorksheet('Sales_Register');

  wsInvoice.views = [{ showGridLines: true }];
  wsProducts.views = [{ state: 'frozen', ySplit: 3 }];
  wsCustomers.views = [{ state: 'frozen', ySplit: 3 }];
  wsRegister.views = [{ state: 'frozen', ySplit: 7 }];

  // =========================================================================
  // 2. PRODUCTS SHEET
  // =========================================================================
  wsProducts.columns = [
    { width: 12 }, { width: 32 }, { width: 16 }, { width: 13 },
    { width: 16 }, { width: 12 }, { width: 16 }, { width: 15 }, { width: 12 }
  ];
  wsProducts.getRow(1).height = 34;
  styleBanner(wsProducts, 'A1:I1', 'PRODUCT & PRICING CATALOG', 'Master SKU Database (Feeds Invoice Dropdowns)');

  const prodHeaders = [
    'Item Code', 'Item Description', 'Category', 'HSN / SAC',
    'Unit Price (INR)', 'GST Rate', 'Cost Price (INR)', 'Gross Margin %', 'Stock Qty'
  ];
  wsProducts.getRow(3).values = prodHeaders;
  styleTableHeader(wsProducts.getRow(3));

  const products = [
    ['SKU-101', 'Business Laptop Pro 14"', 'Hardware', '847130', 58000, 0.18, 46500, 14],
    ['SKU-102', 'Cloud ERP Annual License', 'Software', '998314', 18000, 0.18, 4500, 99],
    ['SKU-103', 'Laser Printer Multifunction', 'Hardware', '844331', 16500, 0.18, 12800, 9],
    ['SKU-104', 'Ergonomic Executive Chair', 'Furniture', '940130', 9200, 0.18, 6400, 22],
    ['SKU-105', 'Dual-Band Wi-Fi 6 Router', 'Networking', '851762', 4500, 0.18, 3100, 35],
    ['SKU-106', 'A4 Copy Paper Box (5 Reams)', 'Stationery', '480256', 1450, 0.12, 1080, 120],
    ['SKU-107', 'IT & GST Setup Consulting', 'Services', '998311', 7500, 0.18, 1500, 99],
    ['SKU-108', 'Wireless Keyboard & Mouse Kit', 'Accessories', '847160', 1850, 0.18, 1200, 48],
    ['SKU-109', 'Thermal Barcode Label Roll', 'Consumables', '482110', 650, 0.05, 420, 200],
    ['SKU-110', 'Annual Maintenance Contract', 'Services', '998713', 12000, 0.18, 3200, 99]
  ];

  products.forEach((p, idx) => {
    const r = 4 + idx;
    const row = wsProducts.getRow(r);
    row.height = 20;
    row.values = [p[0], p[1], p[2], p[3], p[4], p[5], p[6], { formula: `IF(E${r}>0,(E${r}-G${r})/E${r},0)` }, p[7]];
    row.eachCell((cell, col) => {
      styleBorder(cell);
      cell.alignment = { vertical: 'middle', horizontal: col >= 5 ? 'right' : (col === 1 || col === 4 ? 'center' : 'left') };
      if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.slateSoft } };
    });
    row.getCell(5).numFmt = CURRENCY_FMT;
    row.getCell(6).numFmt = PCT_FMT;
    row.getCell(7).numFmt = CURRENCY_FMT;
    row.getCell(8).numFmt = PCT_FMT;
    row.getCell(9).numFmt = '#,##0';
  });

  // =========================================================================
  // 3. CUSTOMERS SHEET
  // =========================================================================
  wsCustomers.columns = [
    { width: 14 }, { width: 28 }, { width: 20 }, { width: 20 },
    { width: 42 }, { width: 28 }, { width: 16 }
  ];
  wsCustomers.getRow(1).height = 34;
  styleBanner(wsCustomers, 'A1:G1', 'CUSTOMER & BILLING MASTER', 'Same-State triggers CGST+SGST; Other States trigger IGST');

  wsCustomers.getRow(3).values = [
    'Customer ID', 'Company / Client Name', 'GSTIN', 'State', 'Billing Address', 'Email', 'Credit Days'
  ];
  styleTableHeader(wsCustomers.getRow(3));

  const customers = [
    ['CUST-01', 'Apex Retail Solutions', '12SAMPLE1001A1Z0', 'Arunachal Pradesh', 'Sample Plot 14, Demo Road, Itanagar, Arunachal Pradesh 791111', 'billing@apexretail.example', 15],
    ['CUST-02', 'NorthStar Logistics Pvt Ltd', '07SAMPLE2002B1Z0', 'Delhi', 'Sample Block 42, Demo Hub, New Delhi 110001', 'accounts@northstar.example', 30],
    ['CUST-03', 'Siang Traders & Co.', '12SAMPLE3003C1Z0', 'Arunachal Pradesh', 'Sample Sector 8, Demo Market, Naharlagun, Arunachal Pradesh 791110', 'finance@siangtraders.example', 15],
    ['CUST-04', 'Vanguard D2C Apparel', '27SAMPLE4004D1Z0', 'Maharashtra', 'Sample Tower 9, Demo Street, Mumbai 400001', 'ap@vanguardd2c.example', 30],
    ['CUST-05', 'Deccan Tech Ventures', '29SAMPLE5005E1Z0', 'Karnataka', 'Sample Park 5, Demo Avenue, Bengaluru 560001', 'pay@deccantech.example', 21],
    ['CUST-06', 'Walk-In Cash Customer', 'UNREGISTERED', 'Arunachal Pradesh', 'Counter Sale — Local Sample Retail', 'walkin@demo.example', 0]
  ];

  customers.forEach((c, idx) => {
    const r = 4 + idx;
    const row = wsCustomers.getRow(r);
    row.height = 21;
    row.values = c;
    row.eachCell((cell, col) => {
      styleBorder(cell);
      cell.alignment = { vertical: 'middle', horizontal: col === 1 || col === 7 ? 'center' : 'left' };
      if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.slateSoft } };
    });
  });

  // =========================================================================
  // 4. INVOICE SHEET (Main Interactive Tax Invoice)
  // =========================================================================
  wsInvoice.columns = [
    { width: 5 },   // A: #
    { width: 30 },  // B: Item Name
    { width: 12 },  // C: HSN/SAC
    { width: 8 },   // D: Qty
    { width: 14 },  // E: Unit Price
    { width: 9 },   // F: Disc %
    { width: 15 },  // G: Taxable Value
    { width: 9 },   // H: GST %
    { width: 13 },  // I: CGST
    { width: 13 },  // J: SGST
    { width: 13 },  // K: IGST
    { width: 16 }   // L: Line Total
  ];

  wsInvoice.getRow(1).height = 24;
  wsInvoice.getRow(2).height = 20;
  wsInvoice.mergeCells('A1:L2');
  const invTitle = wsInvoice.getCell('A1');
  invTitle.value = 'TAX INVOICE   |   MONAMI ENTERPRISES PVT. LTD.';
  invTitle.font = { name: 'Calibri', size: 17, bold: true, color: { argb: COLORS.white } };
  invTitle.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.navy } };
  invTitle.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };

  // Seller Info (Rows 4..7, Cols B..G)
  wsInvoice.mergeCells('B4:G4');
  wsInvoice.getCell('B4').value = 'From: Monami Enterprises Pvt. Ltd.';
  wsInvoice.getCell('B4').font = { name: 'Calibri', size: 12, bold: true, color: { argb: COLORS.textDark } };

  wsInvoice.mergeCells('B5:G5');
  wsInvoice.getCell('B5').value = 'Sample Lane 101, Demo Complex, Itanagar, Arunachal Pradesh - 791111';
  wsInvoice.getCell('B5').font = { name: 'Calibri', size: 10, color: { argb: COLORS.textMuted } };

  wsInvoice.getCell('B6').value = 'Seller State:';
  wsInvoice.getCell('B6').font = { name: 'Calibri', size: 10, bold: true };
  wsInvoice.mergeCells('C6:D6');
  wsInvoice.getCell('C6').value = 'Arunachal Pradesh';
  wsInvoice.getCell('C6').font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF047857' } };
  wsInvoice.getCell('C6').alignment = { vertical: 'middle', horizontal: 'center' };
  wsInvoice.getCell('C6').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.accentSoft } };
  styleBorder(wsInvoice.getCell('C6'));

  wsInvoice.getCell('E6').value = 'GSTIN:';
  wsInvoice.getCell('E6').font = { name: 'Calibri', size: 10, bold: true };
  wsInvoice.mergeCells('F6:G6');
  wsInvoice.getCell('F6').value = '12SAMPLE0000A1Z0';
  wsInvoice.getCell('F6').font = { name: 'Calibri', size: 10 };

  // Invoice Metadata (Rows 4..7, Cols H..L)
  const metaRows = [
    [4, 'Invoice No:', 'INV-2026-001', null],
    [5, 'Invoice Date:', { formula: 'TODAY()' }, DATE_FMT],
    [6, 'Due Date:', { formula: 'J5+IFERROR(INDEX(Customers!$G$4:$G$9,MATCH(C9,Customers!$B$4:$B$9,0)),15)' }, DATE_FMT],
    [7, 'Tax Mode:', { formula: 'IF($C$6=$C$11,"Intra-State (CGST + SGST)","Inter-State (IGST)")' }, null]
  ];
  metaRows.forEach(([r, label, val, fmt]) => {
    wsInvoice.mergeCells(`H${r}:I${r}`);
    const lc = wsInvoice.getCell(`H${r}`);
    lc.value = label;
    lc.font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.textMuted } };
    lc.alignment = { vertical: 'middle', horizontal: 'left' };
    wsInvoice.mergeCells(`J${r}:L${r}`);
    const c = wsInvoice.getCell(`J${r}`);
    c.value = val;
    c.font = { name: 'Calibri', size: 10.5, bold: r === 4 || r === 7, color: { argb: COLORS.textDark } };
    c.alignment = { vertical: 'middle', horizontal: 'right' };
    if (fmt) c.numFmt = fmt;
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: r === 7 ? COLORS.blueSoft : COLORS.slateSoft } };
    styleBorder(c);
  });

  // Bill To Section (Rows 9..12)
  wsInvoice.getCell('B9').value = 'Bill To (Client):';
  wsInvoice.getCell('B9').font = { name: 'Calibri', size: 10.5, bold: true };
  wsInvoice.mergeCells('C9:G9');
  const clientCell = wsInvoice.getCell('C9');
  clientCell.value = 'Apex Retail Solutions';
  clientCell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FF1D4ED8' } };
  clientCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.blueSoft } };
  styleBorder(clientCell, 'FF93C5FD');
  clientCell.dataValidation = {
    type: 'list',
    allowBlank: false,
    formulae: ['=Customers!$B$4:$B$9']
  };

  wsInvoice.getCell('B10').value = 'Buyer GSTIN:';
  wsInvoice.getCell('B10').font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.textMuted } };
  wsInvoice.mergeCells('C10:G10');
  wsInvoice.getCell('C10').value = { formula: 'IF(C9="","",IFERROR(INDEX(Customers!$C$4:$C$9,MATCH(C9,Customers!$B$4:$B$9,0)),""))' };

  wsInvoice.getCell('B11').value = 'Buyer State:';
  wsInvoice.getCell('B11').font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.textMuted } };
  wsInvoice.mergeCells('C11:D11');
  wsInvoice.getCell('C11').value = { formula: 'IF(C9="","",IFERROR(INDEX(Customers!$D$4:$D$9,MATCH(C9,Customers!$B$4:$B$9,0)),""))' };
  wsInvoice.getCell('C11').font = { name: 'Calibri', size: 10, bold: true };
  wsInvoice.getCell('C11').alignment = { vertical: 'middle', horizontal: 'center' };
  wsInvoice.getCell('E11').value = 'Client ID:';
  wsInvoice.getCell('E11').font = { name: 'Calibri', size: 10, color: { argb: COLORS.textMuted } };
  wsInvoice.mergeCells('F11:G11');
  wsInvoice.getCell('F11').value = { formula: 'IF(C9="","",IFERROR(INDEX(Customers!$A$4:$A$9,MATCH(C9,Customers!$B$4:$B$9,0)),""))' };

  wsInvoice.getCell('B12').value = 'Billing Address:';
  wsInvoice.getCell('B12').font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.textMuted } };
  wsInvoice.mergeCells('C12:G12');
  wsInvoice.getCell('C12').value = { formula: 'IF(C9="","",IFERROR(INDEX(Customers!$E$4:$E$9,MATCH(C9,Customers!$B$4:$B$9,0)),""))' };

  // Payment Status Box (Rows 9..11, Cols H..L)
  wsInvoice.mergeCells('H9:I9');
  wsInvoice.getCell('H9').value = 'Amount Paid:';
  wsInvoice.getCell('H9').font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.textMuted } };
  wsInvoice.mergeCells('J9:L9');
  wsInvoice.getCell('J9').value = 50000;
  wsInvoice.getCell('J9').numFmt = CURRENCY_FMT;
  wsInvoice.getCell('J9').alignment = { horizontal: 'right', vertical: 'middle' };
  wsInvoice.getCell('J9').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.accentSoft } };
  styleBorder(wsInvoice.getCell('J9'));

  wsInvoice.mergeCells('H10:I10');
  wsInvoice.getCell('H10').value = 'Balance Due:';
  wsInvoice.getCell('H10').font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.textMuted } };
  wsInvoice.mergeCells('J10:L10');
  wsInvoice.getCell('J10').value = { formula: 'MAX(0,L34-J9)' };
  wsInvoice.getCell('J10').numFmt = CURRENCY_FMT;
  wsInvoice.getCell('J10').font = { name: 'Calibri', size: 10.5, bold: true };
  wsInvoice.getCell('J10').alignment = { horizontal: 'right', vertical: 'middle' };
  styleBorder(wsInvoice.getCell('J10'));

  wsInvoice.mergeCells('H11:I11');
  wsInvoice.getCell('H11').value = 'Status:';
  wsInvoice.getCell('H11').font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.textMuted } };
  wsInvoice.mergeCells('J11:L11');
  wsInvoice.getCell('J11').value = { formula: 'IF(L34=0,"DRAFT",IF(J10<=0,"PAID IN FULL",IF(TODAY()>J6,"OVERDUE","PAYMENT DUE")))' };
  wsInvoice.getCell('J11').font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FF92400E' } };
  wsInvoice.getCell('J11').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.amberSoft } };
  wsInvoice.getCell('J11').alignment = { horizontal: 'center', vertical: 'middle' };
  styleBorder(wsInvoice.getCell('J11'));

  // Line Items Table Header (Row 14)
  const itemHeaders = [
    '#', 'Item Description (Dropdown)', 'HSN / SAC', 'Qty', 'Unit Price',
    'Disc %', 'Taxable Value', 'GST %', 'CGST', 'SGST', 'IGST', 'Line Total'
  ];
  wsInvoice.getRow(14).values = itemHeaders;
  styleTableHeader(wsInvoice.getRow(14));

  const sampleLines = [
    { item: 'Business Laptop Pro 14"', qty: 1, disc: 0.05 },
    { item: 'Cloud ERP Annual License', qty: 2, disc: 0 },
    { item: 'Ergonomic Executive Chair', qty: 3, disc: 0.10 },
    { item: 'IT & GST Setup Consulting', qty: 1, disc: 0 }
  ];

  // Rows 15..26 (12 line items)
  for (let i = 0; i < 12; i++) {
    const r = 15 + i;
    const row = wsInvoice.getRow(r);
    row.height = 20;
    const sample = sampleLines[i];

    row.getCell(1).value = i + 1;
    row.getCell(2).value = sample ? sample.item : null;
    row.getCell(2).dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['=Products!$B$4:$B$13']
    };
    row.getCell(3).value = { formula: `IF(B${r}="","",IFERROR(INDEX(Products!$D$4:$D$13,MATCH(B${r},Products!$B$4:$B$13,0)),""))` };
    row.getCell(4).value = sample ? sample.qty : null;
    row.getCell(5).value = { formula: `IF(B${r}="",0,IFERROR(INDEX(Products!$E$4:$E$13,MATCH(B${r},Products!$B$4:$B$13,0)),0))` };
    row.getCell(6).value = sample ? sample.disc : 0;
    row.getCell(7).value = { formula: `IF(B${r}="",0,ROUND(N(D${r})*E${r}*(1-N(F${r})),2))` };
    row.getCell(8).value = { formula: `IF(B${r}="",0,IFERROR(INDEX(Products!$F$4:$F$13,MATCH(B${r},Products!$B$4:$B$13,0)),0))` };
    row.getCell(9).value = { formula: `IF(G${r}=0,0,IF($C$6=$C$11,ROUND(G${r}*H${r}/2,2),0))` };
    row.getCell(10).value = { formula: `IF(G${r}=0,0,IF($C$6=$C$11,ROUND(G${r}*H${r}/2,2),0))` };
    row.getCell(11).value = { formula: `IF(G${r}=0,0,IF($C$6<>$C$11,ROUND(G${r}*H${r},2),0))` };
    row.getCell(12).value = { formula: `IF(G${r}=0,0,ROUND(G${r}+I${r}+J${r}+K${r},2))` };

    for (let col = 1; col <= 12; col++) {
      const cell = row.getCell(col);
      styleBorder(cell);
      if (i % 2 === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.slateSoft } };
      }
      if (col === 2 || col === 4 || col === 6) {
        // Light blue tint for editable input columns
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF0F9FF' } };
      }
      cell.alignment = {
        vertical: 'middle',
        horizontal: col === 2 ? 'left' : (col === 1 || col === 3 ? 'center' : 'right')
      };
    }

    row.getCell(4).numFmt = '#,##0;;""';
    row.getCell(5).numFmt = CURRENCY_FMT;
    row.getCell(6).numFmt = PCT_FMT;
    row.getCell(7).numFmt = CURRENCY_FMT;
    row.getCell(8).numFmt = PCT_FMT;
    row.getCell(9).numFmt = CURRENCY_FMT;
    row.getCell(10).numFmt = CURRENCY_FMT;
    row.getCell(11).numFmt = CURRENCY_FMT;
    row.getCell(12).numFmt = CURRENCY_FMT;
    row.getCell(12).font = { name: 'Calibri', size: 10.5, bold: true };
  }

  // Row 27: Line Totals
  const totRow = wsInvoice.getRow(27);
  totRow.height = 22;
  wsInvoice.mergeCells('A27:F27');
  totRow.getCell(1).value = 'LINE ITEMS TOTAL';
  totRow.getCell(1).alignment = { vertical: 'middle', horizontal: 'right' };
  totRow.getCell(7).value = { formula: 'SUM(G15:G26)' };
  totRow.getCell(8).value = '';
  totRow.getCell(9).value = { formula: 'SUM(I15:I26)' };
  totRow.getCell(10).value = { formula: 'SUM(J15:J26)' };
  totRow.getCell(11).value = { formula: 'SUM(K15:K26)' };
  totRow.getCell(12).value = { formula: 'SUM(L15:L26)' };

  for (let col = 1; col <= 12; col++) {
    const c = totRow.getCell(col);
    c.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: COLORS.textDark } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
    styleBorder(c, COLORS.indigo);
    if (col >= 7 && col !== 8) {
      c.numFmt = CURRENCY_FMT;
      c.alignment = { vertical: 'middle', horizontal: 'right' };
    }
  }

  // Notes / Instructions Box (Rows 29..35, Cols B..G)
  wsInvoice.mergeCells('B29:G29');
  wsInvoice.getCell('B29').value = 'How to Use This Dynamic Invoice:';
  wsInvoice.getCell('B29').font = { name: 'Calibri', size: 10.5, bold: true };
  const notes = [
    '1. Select a Client in cell C9 — GSTIN, Buyer State & Address auto-fill.',
    '2. Pick items from the B15:B26 dropdowns — HSN, Unit Price & GST % auto-fill.',
    '3. Edit Qty (Col D), Disc % (Col F), and Amount Paid (cell J9).',
    '4. Change Buyer State (try NorthStar Logistics - Delhi) to see CGST+SGST auto-switch to IGST!'
  ];
  notes.forEach((txt, idx) => {
    const r = 30 + idx;
    wsInvoice.mergeCells(`B${r}:G${r}`);
    wsInvoice.getCell(`B${r}`).value = txt;
    wsInvoice.getCell(`B${r}`).font = { name: 'Calibri', size: 9.5, color: { argb: COLORS.textMuted } };
  });

  // Summary Block (Rows 29..35, Cols I..L)
  const summaryRows = [
    [29, 'Taxable Sub-Total:', { formula: 'G27' }, false],
    [30, 'Total CGST:', { formula: 'I27' }, false],
    [31, 'Total SGST:', { formula: 'J27' }, false],
    [32, 'Total IGST:', { formula: 'K27' }, false],
    [33, 'Round Off:', { formula: 'ROUND(L27,0)-L27' }, false],
    [34, 'NET PAYABLE (INR):', { formula: 'ROUND(L27,0)' }, true],
    [35, 'Balance Due (INR):', { formula: 'J10' }, false]
  ];
  summaryRows.forEach(([r, label, formulaVal, isHighlight]) => {
    wsInvoice.getRow(r).height = isHighlight ? 24 : 19;
    wsInvoice.mergeCells(`I${r}:K${r}`);
    const lc = wsInvoice.getCell(`I${r}`);
    const vc = wsInvoice.getCell(`L${r}`);
    lc.value = label;
    vc.value = formulaVal;
    lc.alignment = { vertical: 'middle', horizontal: 'right' };
    vc.alignment = { vertical: 'middle', horizontal: 'right' };
    vc.numFmt = r === 34 ? CURRENCY_INT_FMT : CURRENCY_FMT;

    if (isHighlight) {
      lc.font = { name: 'Calibri', size: 11.5, bold: true, color: { argb: COLORS.white } };
      vc.font = { name: 'Calibri', size: 12, bold: true, color: { argb: COLORS.white } };
      lc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.navy } };
      vc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.navy } };
      styleBorder(lc, COLORS.navy);
      styleBorder(vc, COLORS.navy);
    } else {
      lc.font = { name: 'Calibri', size: 10, bold: r === 35, color: { argb: COLORS.textMuted } };
      vc.font = { name: 'Calibri', size: 10.5, bold: true };
      styleBorder(lc);
      styleBorder(vc);
    }
  });

  // =========================================================================
  // 5. SALES REGISTER & ANALYTICS SHEET
  // =========================================================================
  wsRegister.columns = [
    { width: 15 }, { width: 13 }, { width: 26 }, { width: 20 },
    { width: 13 }, { width: 15 }, { width: 14 }, { width: 16 },
    { width: 15 }, { width: 15 }, { width: 12 }
  ];
  wsRegister.getRow(1).height = 34;
  styleBanner(wsRegister, 'A1:K1', 'SALES REGISTER & RECEIVABLES ANALYTICS', 'Automated Revenue, GST & Collection Tracking');

  // Executive KPI Strip (Rows 3..4)
  const kpis = [
    ['A3:B3', 'A4:B4', 'Total Sales Billed', { formula: 'SUM(H8:H19)' }, CURRENCY_INT_FMT],
    ['C3:D3', 'C4:D4', 'Total Collected', { formula: 'SUM(I8:I19)' }, CURRENCY_INT_FMT],
    ['E3:F3', 'E4:F4', 'Pending Receivables', { formula: 'SUM(J8:J19)' }, CURRENCY_INT_FMT],
    ['G3:H3', 'G4:H4', 'Total GST Collected', { formula: 'SUM(G8:G19)' }, CURRENCY_INT_FMT],
    ['I3:J3', 'I4:J4', 'Collection Rate %', { formula: 'IF(SUM(H8:H19)>0,SUM(I8:I19)/SUM(H8:H19),0)' }, PCT_FMT],
    ['K3:K3', 'K4:K4', 'Paid Invoices', { formula: 'COUNTIF(K8:K19,"Paid")' }, '#,##0']
  ];
  wsRegister.getRow(3).height = 18;
  wsRegister.getRow(4).height = 26;
  kpis.forEach(([lblRange, valRange, lbl, form, fmt]) => {
    if (lblRange.split(':')[0] !== lblRange.split(':')[1]) wsRegister.mergeCells(lblRange);
    if (valRange.split(':')[0] !== valRange.split(':')[1]) wsRegister.mergeCells(valRange);
    const lc = wsRegister.getCell(lblRange.split(':')[0]);
    const vc = wsRegister.getCell(valRange.split(':')[0]);
    lc.value = lbl;
    lc.font = { name: 'Calibri', size: 9.5, bold: true, color: { argb: COLORS.textMuted } };
    lc.alignment = { horizontal: 'center', vertical: 'middle' };
    lc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.slateSoft } };
    styleBorder(lc);

    vc.value = form;
    vc.font = { name: 'Calibri', size: 13, bold: true, color: { argb: COLORS.navy } };
    vc.alignment = { horizontal: 'center', vertical: 'middle' };
    vc.numFmt = fmt;
    vc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.accentSoft } };
    styleBorder(vc);
  });

  wsRegister.getRow(7).values = [
    'Invoice No', 'Date', 'Customer', 'State', 'Tax Mode',
    'Taxable (INR)', 'GST (INR)', 'Invoice Total', 'Amount Paid', 'Balance Due', 'Status'
  ];
  styleTableHeader(wsRegister.getRow(7));

  const ledgerSample = [
    ['INV-2026-001', new Date(2026, 9, 3), 'Apex Retail Solutions', 'Arunachal Pradesh', 124540, 22417.2, 146957.2],
    ['INV-2026-002', new Date(2026, 9, 8), 'NorthStar Logistics Pvt Ltd', 'Delhi', 85000, 15300, 100300],
    ['INV-2026-003', new Date(2026, 9, 15), 'Siang Traders & Co.', 'Arunachal Pradesh', 42000, 7560, 42000],
    ['INV-2026-004', new Date(2026, 9, 24), 'Vanguard D2C Apparel', 'Maharashtra', 110000, 19800, 65000],
    ['INV-2026-005', new Date(2026, 10, 2), 'Deccan Tech Ventures', 'Karnataka', 64000, 11520, 75520],
    ['INV-2026-006', new Date(2026, 10, 11), 'Apex Retail Solutions', 'Arunachal Pradesh', 31500, 5670, 0],
    ['INV-2026-007', new Date(2026, 10, 19), 'Walk-In Cash Customer', 'Arunachal Pradesh', 18400, 3312, 21712],
    ['INV-2026-008', new Date(2026, 10, 28), 'NorthStar Logistics Pvt Ltd', 'Delhi', 96000, 17280, 50000]
  ];

  for (let i = 0; i < 12; i++) {
    const r = 8 + i;
    const row = wsRegister.getRow(r);
    row.height = 20;
    const d = ledgerSample[i];

    row.getCell(1).value = d ? d[0] : null;
    row.getCell(2).value = d ? d[1] : null;
    row.getCell(3).value = d ? d[2] : null;
    row.getCell(4).value = d ? d[3] : null;
    row.getCell(5).value = { formula: `IF(D${r}="","",IF(D${r}=Invoice!$C$6,"CGST+SGST","IGST"))` };
    row.getCell(6).value = d ? d[4] : null;
    row.getCell(7).value = d ? d[5] : null;
    row.getCell(8).value = { formula: `IF(A${r}="",0,N(F${r})+N(G${r}))` };
    row.getCell(9).value = d ? d[6] : null;
    row.getCell(10).value = { formula: `IF(A${r}="",0,MAX(0,H${r}-N(I${r})))` };
    row.getCell(11).value = { formula: `IF(A${r}="","",IF(J${r}<=0,"Paid",IF(N(I${r})>0,"Partial","Pending")))` };

    row.eachCell((cell, col) => {
      styleBorder(cell);
      if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.slateSoft } };
      cell.alignment = {
        vertical: 'middle',
        horizontal: col >= 6 && col <= 10 ? 'right' : (col === 1 || col === 2 || col === 5 || col === 11 ? 'center' : 'left')
      };
    });

    row.getCell(2).numFmt = DATE_FMT;
    [6, 7, 8, 9, 10].forEach(c => { row.getCell(c).numFmt = CURRENCY_FMT; });
  }

  const outPath = path.join(__dirname, 'SmartGST_Invoice_System.xlsx');
  await wb.xlsx.writeFile(outPath);
  console.log('Generated:', outPath);
}

buildWorkbook().catch((err) => {
  console.error(err);
  process.exit(1);
});
