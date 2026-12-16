// NORDMEX 2026 Profit & Tax Tracker Bundle
// Install: npm install exceljs
// Run:     node build-bundle.mjs
//
// Creates: NORDMEX-2026-Profit-Tax-Bundle.xlsx
// Notes:
// - This is a bookkeeping/planning template, not tax or legal advice.
// - Tax reserve is a user-selected planning percentage, not an IRS tax calculation.
// - Amazon/eBay fee defaults are left at 0% because fees vary by plan, category,
//   fulfilment method and country. Enter your actual effective rates on START HERE.
// - ExcelJS does not currently create native Excel charts. The dashboard includes
//   chart-ready monthly data and formatted visual bars; add native charts in Excel
//   or Google Sheets from the monthly summary range if desired.

import ExcelJS from 'exceljs';

const OUT = 'NORDMEX-2026-Profit-Tax-Bundle.xlsx';
const wb = new ExcelJS.Workbook();
wb.creator = 'NORDMEX';
wb.subject = '2026 business, e-commerce and freelancer profit and tax tracker';
wb.title = 'NORDMEX 2026 Profit & Tax Tracker Bundle';
wb.company = 'NORDMEX';
wb.created = new Date();

const C = {
  navy: '0F172A', slate: '334155', emerald: '10B981', emeraldLight: 'D1FAE5',
  blueInput: 'DBEAFE', blueText: '1D4ED8', white: 'FFFFFF', stripe: 'F1F5F9',
  border: 'CBD5E1', muted: '64748B', redLight: 'FEE2E2', red: 'B91C1C',
  amber: 'FEF3C7', green: 'DCFCE7', purple: 'EDE9FE'
};
const currencyFmt = '"$"#,##0.00;[Red]("$"#,##0.00);-';
const percentFmt = '0.0%;[Red](0.0%);-';
const dateFmt = 'mmm d, yyyy';
const monthFmt = 'mmm yyyy';
const moneyCols = new Set();

function title(ws, text, subtitle, endCol=6) {
  ws.mergeCells(1,1,1,endCol);
  ws.getCell(1,1).value = text;
  ws.getCell(1,1).font = { name:'Aptos Display', size:18, bold:true, color:C.white };
  ws.getCell(1,1).fill = { type:'pattern', pattern:'solid', fgColor:{argb:C.navy} };
  ws.getCell(1,1).alignment = { vertical:'middle' };
  ws.getRow(1).height = 34;
  ws.mergeCells(2,1,2,endCol);
  ws.getCell(2,1).value = subtitle;
  ws.getCell(2,1).font = { name:'Aptos', size:10, italic:true, color:C.muted };
  ws.getRow(2).height = 22;
}
function header(row) {
  row.height = 30;
  row.eachCell(cell => {
    cell.font = { bold:true, color:C.white, name:'Aptos', size:10 };
    cell.fill = { type:'pattern', pattern:'solid', fgColor:{argb:C.slate} };
    cell.alignment = { vertical:'middle', horizontal:'center', wrapText:true };
    cell.border = { bottom:{style:'medium', color:C.emerald} };
  });
}
function setupSheet(ws, widths) {
  ws.views = [{ state:'frozen', ySplit:4, xSplit:0, showGridLines:false }];
  ws.properties.defaultRowHeight = 20;
  widths.forEach((w,i)=>ws.getColumn(i+1).width=w);
  ws.eachRow(row => row.eachCell(cell => {
    cell.font = { name:'Aptos', size:10, color:'1E293B' };
    cell.alignment = { vertical:'middle' };
  }));
}
function zebra(ws, start, end, cols) {
  for(let r=start;r<=end;r++){
    if(r%2===0) for(let c=1;c<=cols;c++){
      ws.getCell(r,c).fill={type:'pattern',pattern:'solid',fgColor:{argb:C.stripe}};
    }
  }
}
function input(cell, value, fmt) {
  cell.value=value;
  cell.fill={type:'pattern',pattern:'solid',fgColor:{argb:C.blueInput}};
  cell.font={name:'Aptos',size:10,bold:true,color:C.blueText};
  cell.border={bottom:{style:'thin',color:'93C5FD'}};
  if(fmt) cell.numFmt=fmt;
}
function formula(cell, value, fmt) {
  cell.value={formula:value};
  if(fmt) cell.numFmt=fmt;
  cell.font={name:'Aptos',size:10,color:'0F172A'};
}
function listValidation(ws, address, formulae) {
  ws.getCell(address).dataValidation = {
    type:'list', allowBlank:true, formulae:[`"${formulae.join(',')}"`],
    showErrorMessage:true, errorTitle:'Choose a listed value',
    error:'Please select a value from the dropdown.'
  };
}
function addTableHeader(ws, row, labels) {
  labels.forEach((v,i)=>ws.getCell(row,i+1).value=v);
  header(ws.getRow(row));
}
function applyCurrency(ws, cols, start, end) {
  cols.forEach(col=>{ for(let r=start;r<=end;r++) ws.getCell(r,col).numFmt=currencyFmt; });
}
function addNote(ws, row, text, endCol) {
  ws.mergeCells(row,1,row,endCol);
  const c=ws.getCell(row,1); c.value=text;
  c.font={italic:true,size:9,color:C.muted};
  c.alignment={wrapText:true,vertical:'middle'};
  c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'F8FAFC'}};
  ws.getRow(row).height=30;
}

// 1) START HERE
{
  const ws=wb.addWorksheet('START HERE');
  title(ws,'NORDMEX | 2026 PROFIT & TAX TRACKER','Start with the blue cells. Enter your own rates and review the notes before relying on any estimate.',4);
  setupSheet(ws,[38,24,22,72]);
  addTableHeader(ws,4,['Setting','Your input','Format / default','How this setting is used']);
  const rows=[
    ['Business Name','Your Business','Text','Shown on the dashboard and used as your workbook label.'],
    ['Currency Symbol','$','Text','Display preference. Excel number formats below use USD-style formatting; change formats if using another currency.'],
    ['Target Net Profit Margin',0.20,'20.0%','Used by the pricing calculator to calculate a minimum viable price.'],
    ['Estimated Tax Reserve',0.25,'25.0%','A planning reserve only. It is not your effective tax rate or a tax liability calculation.'],
    ['Etsy fee rate',0.065,'6.5%','Simple estimated percentage of gross order revenue; verify the fee base and all extra charges in your seller statement.'],
    ['Shopify processing rate',0.029,'2.9%','Illustrative card processing percentage; actual rates vary by plan, region and payment method.'],
    ['Shopify fixed processing fee',0.30,'$0.30','Illustrative fixed processing amount per order; verify your plan and region.'],
    ['Stripe / PayPal rate',0.029,'2.9%','Illustrative rate for direct payments; verify your actual provider pricing.'],
    ['Stripe / PayPal fixed fee',0.30,'$0.30','Illustrative fixed processing amount per transaction.'],
    ['Amazon FBA effective fee rate',0,'0.0%','Enter your own effective fee rate. Amazon fees vary; no default is assumed.'],
    ['eBay effective fee rate',0,'0.0%','Enter your own effective fee rate. eBay fees vary; no default is assumed.'],
    ['Direct platform fee rate',0,'0.0%','Optional additional direct-platform fee rate, separate from the Stripe/PayPal processor rate.']
  ];
  rows.forEach((r,i)=>{
    const n=5+i;
    ws.getCell(n,1).value=r[0];
    input(ws.getCell(n,2),r[1], i===2||i===3||i>=4&&i!==6&&i!==8 ? percentFmt : undefined);
    ws.getCell(n,3).value=r[2];
    ws.getCell(n,4).value=r[3];
    ws.getCell(n,4).alignment={wrapText:true,vertical:'middle'};
    ws.getRow(n).height=29;
  });
  addNote(ws,18,'Important: This workbook is a general recordkeeping and planning aid. U.S. tax categories, deductibility, sales-tax/VAT obligations, estimated-payment rules and platform fees depend on your facts and location. Keep source receipts and confirm treatment with a qualified tax professional.',4);
  addNote(ws,19,'Sample data is included in the order and invoice logs so the dashboard displays immediately. Delete only the sample transaction rows (not the formula columns) before entering your own records.',4);
  ws.autoFilter={from:'A4',to:'D16'};
  ws.getColumn(2).width=25;
}

// 3) E-Commerce log
{
  const ws=wb.addWorksheet('E-Commerce Orders');
  title(ws,'E-COMMERCE & ORDER PROFIT LOG','Enter one row per order. Blue dropdowns are editable; calculated columns contain formulas.',11);
  const labels=['Date','Order ID','Platform','Product Name','Gross Sale ($)','Shipping Collected ($)','Product COGS ($)','Ad Spend ($)','Platform & Processing Fees ($)','Net Profit ($)','Profit Margin (%)'];
  addTableHeader(ws,4,labels);
  setupSheet(ws,[15,16,18,25,17,20,17,15,24,17,16]);
  const samples=[
    ['2026-01-08','ORD-26001','Etsy','Minimalist Desk Planner',42,4,9,3],
    ['2026-01-19','ORD-26002','Shopify','Insulated Travel Bottle',36,5,11,2],
    ['2026-02-04','ORD-26003','Amazon FBA','Cable Organizer Set',24,0,6,1.5],
    ['2026-02-21','ORD-26004','eBay','Vintage Style Notebook',18,4,4.5,0.5],
    ['2026-03-12','ORD-26005','Direct','Digital Template Pack',29,0,1,4],
    ['2026-04-03','ORD-26006','Etsy','Printable Budget Kit',16,0,1,1],
    ['2026-05-17','ORD-26007','Shopify','Ceramic Coffee Mug',28,6,8,2.5],
    ['2026-07-09','ORD-26008','Direct','Brand Asset Bundle',55,0,2,7],
    ['2026-09-22','ORD-26009','Amazon FBA','Travel Pouch',32,3,10,2],
    ['2026-11-14','ORD-26010','eBay','Desk Accessory Set',44,5,13,3]
  ];
  for(let i=0;i<1000;i++){
    const r=5+i;
    if(i<samples.length){
      const s=samples[i];
      ws.getCell(r,1).value=new Date(s[0]+'T12:00:00');
      s.slice(1).forEach((v,j)=>ws.getCell(r,j+2).value=v);
    }
    listValidation(ws,`C${r}`,['Etsy','Shopify','Amazon FBA','eBay','Direct']);
    formula(ws.getCell(r,9),`IF(C${r}="Etsy",(E${r}+F${r})*'START HERE'!$B$9,IF(C${r}="Shopify",(E${r}+F${r})*'START HERE'!$B$10+'START HERE'!$B$11,IF(C${r}="Amazon FBA",(E${r}+F${r})*'START HERE'!$B$14,IF(C${r}="eBay",(E${r}+F${r})*'START HERE'!$B$15,IF(C${r}="Direct",(E${r}+F${r})*'START HERE'!$B$16+(E${r}>0)*'START HERE'!$B$12,0)))))`,currencyFmt);
    formula(ws.getCell(r,10),`E${r}+F${r}-G${r}-H${r}-I${r}`,currencyFmt);
    formula(ws.getCell(r,11),`IF(E${r}+F${r}=0,0,J${r}/(E${r}+F${r}))`,percentFmt);
    ws.getCell(r,1).numFmt=dateFmt;
  }
  zebra(ws,5,1004,11);
  addNote(ws,1006,'Sample rows: rows 5–14. To remove examples, select and clear A5:H14 only; keep formulas in I:K. Then enter your own transactions. Platform fee estimates are simplified and may not include every marketplace, listing, advertising, fulfilment, refund or tax charge.',11);
  ws.autoFilter={from:'A4',to:'K1004'};
}

// 4) Freelancer invoices
{
  const ws=wb.addWorksheet('Freelance Invoices');
  title(ws,'FREELANCE & CLIENT INVOICE TRACKER','Track invoice status, processor fees, subcontractor costs and a planning tax reserve.',11);
  const labels=['Invoice #','Client Name','Project / Retainer','Issue Date','Due Date','Status','Gross Invoice ($)','Payment Processor Fee ($)','Subcontractor Cost ($)','Net Take-Home ($)','Tax Reserve Set-Aside ($)'];
  addTableHeader(ws,4,labels);
  setupSheet(ws,[16,22,27,15,15,16,18,23,20,18,22]);
  const samples=[
    ['INV-26001','Northstar Studio','Website content package','2026-01-12','2026-01-26','Paid',850,0,120],
    ['INV-26002','Brightline Co.','Monthly design retainer','2026-02-02','2026-02-16','Paid',1200,0,180],
    ['INV-26003','Maple & Main','Landing page build','2026-03-05','2026-03-19','Sent',950,0,150],
    ['INV-26004','Atlas Digital','SEO consulting','2026-04-10','2026-04-24','Paid',700,0,0],
    ['INV-26005','Studio West','Product photography coordination','2026-06-03','2026-06-17','Draft',600,0,100]
  ];
  for(let i=0;i<500;i++){
    const r=5+i;
    if(i<samples.length){
      const s=samples[i];
      [1,2,3].forEach((c,j)=>ws.getCell(r,c).value=s[j]);
      ws.getCell(r,4).value=new Date(s[3]+'T12:00:00');
      ws.getCell(r,5).value=new Date(s[4]+'T12:00:00');
      ws.getCell(r,6).value=s[5];
      [7,8,9].forEach((c,j)=>ws.getCell(r,c).value=s[6+j]);
    }
    listValidation(ws,`F${r}`,['Paid','Sent','Overdue','Draft']);
    formula(ws.getCell(r,8),`IF(G${r}=0,0,G${r}*'START HERE'!$B$12+'START HERE'!$B$13)`,currencyFmt);
    formula(ws.getCell(r,10),`G${r}-H${r}-I${r}`,currencyFmt);
    formula(ws.getCell(r,11),`IF(J${r}>0,J${r}*'START HERE'!$B$8,0)`,currencyFmt);
    ws.getCell(r,4).numFmt=dateFmt; ws.getCell(r,5).numFmt=dateFmt;
  }
  zebra(ws,5,504,11);
  ws.addConditionalFormatting({ref:'F5:F504',rules:[
    {type:'containsText',operator:'containsText',text:'Overdue',style:{fill:{type:'pattern',pattern:'solid',bgColor:{argb:C.redLight}},font:{color:{argb:C.red},bold:true}}},
    {type:'containsText',operator:'containsText',text:'Paid',style:{fill:{type:'pattern',pattern:'solid',bgColor:{argb:C.emeraldLight}},font:{color:{argb:'047857'},bold:true}}}
  ]});
  addNote(ws,506,'Sample rows: rows 5–9. Clear A5:G9 and I5:I9 to remove sample inputs; keep formulas in H, J and K. Fee formula uses the Stripe/PayPal planning rate and fixed fee from START HERE; replace it if your actual processor differs.',11);
  ws.autoFilter={from:'A4',to:'K504'};
}

// 5) Expenses
{
  const ws=wb.addWorksheet('Business Expenses');
  title(ws,'TAX-DEDUCTIBLE BUSINESS EXPENSES','Record business expenses with dates, categories, payees and amounts. Confirm tax treatment before filing.',6);
  const labels=['Date','Expense Description','Category','Vendor / Payee','Amount ($)','Business Use %'];
  addTableHeader(ws,4,labels);
  setupSheet(ws,[16,30,28,24,18,18]);
  const cats=['Software & SaaS','Advertising & Marketing','Home Office & Internet','Equipment & Supplies','Contractor Labor','Education & Courses','Travel & Meals','Bank & Merchant Fees'];
  for(let i=0;i<1000;i++){
    const r=5+i;
    listValidation(ws,`C${r}`,cats);
    ws.getCell(r,1).numFmt=dateFmt;
    ws.getCell(r,5).numFmt=currencyFmt;
    ws.getCell(r,6).numFmt=percentFmt;
  }
  zebra(ws,5,1004,6);
  ws.getCell('H4').value='Category'; ws.getCell('I4').value='Recorded total ($)'; header(ws.getRow(4));
  ws.getColumn(8).width=30; ws.getColumn(9).width=22;
  cats.forEach((cat,i)=>{
    const r=5+i;
    ws.getCell(r,8).value=cat;
    formula(ws.getCell(r,9),`SUMIFS($E$5:$E$1004,$C$5:$C$1004,H${r})`,currencyFmt);
  });
  ws.getCell('H14').value='Total recorded expenses';
  formula(ws.getCell('I14'),'SUM(E5:E1004)',currencyFmt);
  ws.getCell('H14').font={bold:true,color:C.white};
  ws.getCell('I14').font={bold:true,color:C.emerald};
  ws.getCell('H14').fill={type:'pattern',pattern:'solid',fgColor:{argb:C.navy}};
  addNote(ws,1006,'These are broad bookkeeping labels, not a complete or authoritative IRS Schedule C category list. Some costs require allocation, substantiation or special treatment; meals, home office, education, equipment and travel rules can be fact-specific. Amounts are not automatically tax-deductible merely because they are entered here.',9);
  ws.autoFilter={from:'A4',to:'F1004'};
}

// 6) Quarterly tax planner
{
  const ws=wb.addWorksheet('Quarterly Tax Planner');
  title(ws,'QUARTERLY ESTIMATED TAX PLANNER | 2026','Planning estimate only. U.S. federal general due dates shown; weekend/holiday adjustments and individual rules may apply.',7);
  const labels=['Quarter','Profit Period','Start Date','End Date','Estimated Net Profit ($)','Suggested Reserve ($)','IRS General Due Date'];
  addTableHeader(ws,4,labels);
  setupSheet(ws,[15,22,16,16,24,22,24]);
  const qs=[
    ['Q1','Jan–Mar',new Date('2026-01-01T12:00:00'),new Date('2026-03-31T12:00:00'),new Date('2026-04-15T12:00:00')],
    ['Q2','Apr–Jun',new Date('2026-04-01T12:00:00'),new Date('2026-06-30T12:00:00'),new Date('2026-06-15T12:00:00')],
    ['Q3','Jul–Sep',new Date('2026-07-01T12:00:00'),new Date('2026-09-30T12:00:00'),new Date('2026-09-15T12:00:00')],
    ['Q4','Oct–Dec',new Date('2026-10-01T12:00:00'),new Date('2026-12-31T12:00:00'),new Date('2027-01-15T12:00:00')]
  ];
  qs.forEach((q,i)=>{
    const r=5+i;
    ws.getCell(r,1).value=q[0]; ws.getCell(r,2).value=q[1];
    ws.getCell(r,3).value=q[2]; ws.getCell(r,4).value=q[3]; ws.getCell(r,7).value=q[4];
    ws.getCell(r,3).numFmt=dateFmt; ws.getCell(r,4).numFmt=dateFmt; ws.getCell(r,7).numFmt=dateFmt;
    formula(ws.getCell(r,5),`SUMIFS('E-Commerce Orders'!$J$5:$J$1004,'E-Commerce Orders'!$A$5:$A$1004,">="&C${r},'E-Commerce Orders'!$A$5:$A$1004,"<="&D${r})+SUMIFS('Freelance Invoices'!$J$5:$J$504,'Freelance Invoices'!$D$5:$D$504,">="&C${r},'Freelance Invoices'!$D$5:$D$504,"<="&D${r})-SUMIFS('Business Expenses'!$E$5:$E$1004,'Business Expenses'!$A$5:$A$1004,">="&C${r},'Business Expenses'!$A$5:$A$1004,"<="&D${r})`,currencyFmt);
    formula(ws.getCell(r,6),`IF(E${r}>0,E${r}*'START HERE'!$B$8,0)`,currencyFmt);
  });
  ws.getCell('A11').value='Payment Status';
  ws.getCell('B11').value='Paid / Pending';
  ws.getCell('C11').value='Amount Actually Paid ($)';
  header(ws.getRow(11));
  for(let i=0;i<4;i++){
    const r=12+i;
    ws.getCell(r,1).value=qs[i][0];
    listValidation(ws,`B${r}`,['Paid','Pending']);
    ws.getCell(r,2).value='Pending';
    ws.getCell(r,3).numFmt=currencyFmt;
  }
  addNote(ws,17,'For calendar-year individuals, the general 2026 estimated-tax payment dates are Apr 15, Jun 15, Sep 15, 2026 and Jan 15, 2027. The fourth payment date is in the following year. The quarterly income periods used for tax installments are not evenly spaced: IRS periods are Jan–Mar, Apr–May, Jun–Aug and Sep–Dec. This workbook uses conventional Q1–Q4 calendar quarters for tracking profit; consult IRS Form 1040-ES / Publication 505 for the actual required installment calculation, safe-harbor rules, exceptions and payment adjustments.',7);
  addNote(ws,18,'Official reference: IRS Publication 505 (2026), Estimated Tax — https://www.irs.gov/publications/p505. Dates can shift when a due date falls on a weekend or legal holiday.',7);
  ws.autoFilter={from:'A4',to:'G8'};
}

// 2) Dashboard
{
  const ws=wb.addWorksheet('Executive Dashboard',0);
  title(ws,'NORDMEX | 2026 EXECUTIVE DASHBOARD','Live summary from the order, invoice and expense logs. Replace sample rows with your own records.',8);
  setupSheet(ws,[24,19,4,24,19,4,24,19]);
  const cards=[
    ['A4','Total Gross Revenue','B5',`SUM('E-Commerce Orders'!E5:E1004)+SUM('E-Commerce Orders'!F5:F1004)+SUM('Freelance Invoices'!G5:G504)`,currencyFmt],
    ['D4','Total COGS & Ad Spend','E5',`SUM('E-Commerce Orders'!G5:G1004)+SUM('E-Commerce Orders'!H5:H1004)`,currencyFmt],
    ['G4','Platform & Payment Fees','H5',`SUM('E-Commerce Orders'!I5:I1004)+SUM('Freelance Invoices'!H5:H504)`,currencyFmt],
    ['A8','Deductible Expense Entries','B9',`SUM('Business Expenses'!E5:E1004)`,currencyFmt],
    ['D8','Net Profit (Planning)','E9',`B5-E5-H5-B9-SUM('Freelance Invoices'!I5:I504)`,currencyFmt],
    ['G8','Actual Net Margin','H9',`IF(B5=0,0,E9/B5)`,percentFmt],
    ['A12','Recommended Tax Reserve','B13',`IF(E9>0,E9*'START HERE'!$B$8,0)`,currencyFmt]
  ];
  cards.forEach(([labCell,label,valCell,f,fmt])=>{
    ws.getCell(labCell).value=label;
    ws.getCell(labCell).font={bold:true,color:C.white,size:10};
    ws.getCell(labCell).fill={type:'pattern',pattern:'solid',fgColor:{argb:C.navy}};
    ws.getCell(valCell).value={formula:f};
    ws.getCell(valCell).numFmt=fmt;
    ws.getCell(valCell).font={bold:true,size:16,color:C.emerald};
    ws.getCell(valCell).fill={type:'pattern',pattern:'solid',fgColor:{argb:C.emeraldLight}};
    ws.getCell(valCell).alignment={vertical:'middle'};
    ws.getRow(ws.getCell(valCell).row).height=32;
  });
  ws.mergeCells('A15:H15'); ws.getCell('A15').value='MONTHLY PERFORMANCE | 2026';
  ws.getCell('A15').font={bold:true,color:C.white,size:12};
  ws.getCell('A15').fill={type:'pattern',pattern:'solid',fgColor:{argb:C.navy}};
  const heads=['Month','Revenue ($)','Operating Costs & Fees ($)','Deductible Expenses ($)','Net Profit ($)','Revenue Bar','Profit Bar',''];
  heads.forEach((v,i)=>ws.getCell(16,i+1).value=v); header(ws.getRow(16));
  for(let i=0;i<12;i++){
    const r=17+i, month=i+1;
    ws.getCell(r,1).value=new Date(2026,month-1,1); ws.getCell(r,1).numFmt=monthFmt;
    const start=`DATE(2026,${month},1)`, end=`DATE(2026,${month+1},1)`;
    const orderRevenue=`SUMIFS('E-Commerce Orders'!$E$5:$E$1004,'E-Commerce Orders'!$A$5:$A$1004,">="&${start},'E-Commerce Orders'!$A$5:$A$1004,"<"&${end})+SUMIFS('E-Commerce Orders'!$F$5:$F$1004,'E-Commerce Orders'!$A$5:$A$1004,">="&${start},'E-Commerce Orders'!$A$5:$A$1004,"<"&${end})`;
    const invoiceRevenue=`SUMIFS('Freelance Invoices'!$G$5:$G$504,'Freelance Invoices'!$D$5:$D$504,">="&${start},'Freelance Invoices'!$D$5:$D$504,"<"&${end})`;
    formula(ws.getCell(r,2),`${orderRevenue}+${invoiceRevenue}`,currencyFmt);
    const orderCost=`SUMIFS('E-Commerce Orders'!$G$5:$G$1004,'E-Commerce Orders'!$A$5:$A$1004,">="&${start},'E-Commerce Orders'!$A$5:$A$1004,"<"&${end})+SUMIFS('E-Commerce Orders'!$H$5:$H$1004,'E-Commerce Orders'!$A$5:$A$1004,">="&${start},'E-Commerce Orders'!$A$5:$A$1004,"<"&${end})+SUMIFS('E-Commerce Orders'!$I$5:$I$1004,'E-Commerce Orders'!$A$5:$A$1004,">="&${start},'E-Commerce Orders'!$A$5:$A$1004,"<"&${end})`;
    const invoiceCost=`SUMIFS('Freelance Invoices'!$H$5:$H$504,'Freelance Invoices'!$D$5:$D$504,">="&${start},'Freelance Invoices'!$D$5:$D$504,"<"&${end})+SUMIFS('Freelance Invoices'!$I$5:$I$504,'Freelance Invoices'!$D$5:$D$504,">="&${start},'Freelance Invoices'!$D$5:$D$504,"<"&${end})`;
    formula(ws.getCell(r,3),`${orderCost}+${invoiceCost}`,currencyFmt);
    formula(ws.getCell(r,4),`SUMIFS('Business Expenses'!$E$5:$E$1004,'Business Expenses'!$A$5:$A$1004,">="&${start},'Business Expenses'!$A$5:$A$1004,"<"&${end})`,currencyFmt);
    formula(ws.getCell(r,5),`B${r}-C${r}-D${r}`,currencyFmt);
    formula(ws.getCell(r,6),`IF(MAX($B$17:$B$28)=0,0,B${r}/MAX($B$17:$B$28))`,percentFmt);
    formula(ws.getCell(r,7),`IF(MAX($B$17:$B$28)=0,0,IF(E${r}>0,E${r}/MAX($B$17:$B$28),0))`,percentFmt);
  }
  zebra(ws,17,28,7);
  ws.addConditionalFormatting({ref:'F17:G28',rules:[{type:'dataBar',showValue:true, minLength:0,maxLength:100, color:C.emerald}]});
  ws.mergeCells('A30:H30');
  ws.getCell('A30').value='Chart-ready data: select A16:B28 for a monthly revenue chart and A16:A28 plus E16:E28 for a net-profit line chart in Excel or Google Sheets.';
  ws.getCell('A30').font={italic:true,color:C.muted,size:9};
  ws.getCell('A30').alignment={wrapText:true};
  ws.getRow(30).height=30;
  ws.views=[{state:'frozen',ySplit:16,showGridLines:false}];
}

// 7) Pricing calculator
{
  const ws=wb.addWorksheet('Pricing Calculator');
  title(ws,'PRODUCT & SERVICE PRICING CALCULATOR','Model unit economics before launching a product, service package or hourly rate.',6);
  setupSheet(ws,[34,22,22,22,22,22]);
  addTableHeader(ws,4,['Input / Output','Value','Notes','','','']);
  const inputs=[
    ['Proposed selling price / hourly rate',40,'Enter your intended price.'],
    ['Unit COGS / direct delivery cost',10,'Include materials, fulfilment or direct labour per unit.'],
    ['Variable fee rate',0.029,'Use your effective percentage fee.'],
    ['Fixed fee per sale',0.30,'Use the fixed payment/platform fee per transaction.'],
    ['Ad spend per unit',3,'Average acquisition cost allocated to one sale.'],
    ['Target net profit margin',null,'Linked to START HERE target margin.']
  ];
  inputs.forEach((x,i)=>{
    const r=5+i; ws.getCell(r,1).value=x[0];
    if(i===5) formula(ws.getCell(r,2),`'START HERE'!B7`,percentFmt);
    else input(ws.getCell(r,2),x[1],i===2?percentFmt:currencyFmt);
    ws.getCell(r,3).value=x[2]; ws.getCell(r,3).font={italic:true,color:C.muted,size:9};
  });
  ws.getCell('A13').value='Break-Even ROAS';
  formula(ws.getCell('B13'),`IF(B5-B6-B5*B7<=0,0,B5/(B5-B6-B5*B7))`,'0.00"x"');
  ws.getCell('C13').value='Revenue / ad spend required to cover product cost and percentage fees; excludes overhead and fixed fee nuance.';
  ws.getCell('A14').value='Minimum Viable Price';
  formula(ws.getCell('B14'),`IF(1-B7-B10<=0,0,(B6+B8)/(1-B7-B10))`,currencyFmt);
  ws.getCell('C14').value='Price needed to cover direct cost and fixed fee while meeting target margin; ad spend per unit is included below.';
  // include ad cost in minimum price equation
  formula(ws.getCell('B14'),`IF(1-B7-B10<=0,0,(B6+B8+B9)/(1-B7-B10))`,currencyFmt);
  ws.getCell('A16').value='Units Sold';
  ws.getCell('B16').value='Revenue';
  ws.getCell('C16').value='Total Variable Costs';
  ws.getCell('D16').value='Estimated Profit';
  ws.getCell('E16').value='Profit Margin';
  header(ws.getRow(16));
  [10,50,100,500].forEach((u,i)=>{
    const r=17+i; ws.getCell(r,1).value=u;
    formula(ws.getCell(r,2),`$B$5*A${r}`,currencyFmt);
    formula(ws.getCell(r,3),`A${r}*($B$6+$B$5*$B$7+$B$8+$B$9)`,currencyFmt);
    formula(ws.getCell(r,4),`B${r}-C${r}`,currencyFmt);
    formula(ws.getCell(r,5),`IF(B${r}=0,0,D${r}/B${r})`,percentFmt);
  });
  zebra(ws,17,20,5);
  addNote(ws,22,'Break-even ROAS is a simplified unit-economics estimate and assumes ad spend is measured per unit. It does not include fixed overhead, refunds, discounts, sales tax/VAT, returns, inventory carrying costs or income taxes. Use your actual blended fee rate and cost assumptions.',6);
  ws.getCell('B7').numFmt=percentFmt;
}

// Global styling / print settings
for(const ws of wb.worksheets){
  ws.eachRow((row)=>{
    row.eachCell((cell)=>{
      if(!cell.font || !cell.font.name) cell.font={name:'Aptos',size:10};
      if(cell.value && typeof cell.value==='string') cell.alignment={...(cell.alignment||{}),vertical:'middle'};
    });
  });
  ws.pageSetup={orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:0};
  ws.pageSetup.margins={left:0.25,right:0.25,top:0.5,bottom:0.5,header:0.2,footer:0.2};
  ws.headerFooter.oddFooter='&LNORDMEX 2026 Profit & Tax Tracker&RPage &P of &N';
}

await wb.xlsx.writeFile(OUT);
console.log(`Created ${OUT}`);
console.log('Open in Excel or upload to Google Drive and choose Open with Google Sheets.');
console.log('Before use: review START HERE rates, remove sample transactions, and confirm local tax treatment.');
