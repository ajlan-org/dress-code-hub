import fs from "node:fs/promises";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = "/Users/ajlan/Documents/excel/outputs/enfraa_growth_os_2026";
const outputPath = `${outputDir}/Enfraa_Growth_OS_2026.xlsx`;

const wb = Workbook.create();

const colors = {
  navy: "#0F172A",
  teal: "#0F766E",
  mint: "#CCFBF1",
  green: "#16A34A",
  amber: "#F59E0B",
  red: "#DC2626",
  blue: "#2563EB",
  indigo: "#4F46E5",
  purple: "#7C3AED",
  surface: "#F8FAFC",
  panel: "#FFFFFF",
  line: "#CBD5E1",
  soft: "#E2E8F0",
  text: "#111827",
  muted: "#64748B",
  input: "#FEF3C7",
};

const currencyFmt = '[$₹-en-IN]#,##0';
const pctFmt = "0.0%";
const dateFmt = "yyyy-mm-dd";

const sheets = [
  "KPI Dashboard",
  "Leads CRM",
  "Customers",
  "Revenue Tracker",
  "Partner Management",
  "Daily Activity Tracker",
  "30-Day Growth Plan",
  "90-Day Growth Roadmap",
  "Instagram Content Calendar",
  "Testimonials",
  "Kerala Expansion Tracker",
  "Goals Dashboard",
];

const ws = Object.fromEntries(sheets.map((name) => [name, wb.worksheets.add(name)]));

function styleSheet(sheet) {
  sheet.showGridLines = false;
  sheet.getRange("A1:Z220").format.fill = { color: colors.surface };
  sheet.getRange("A1:Z220").format.font = { name: "Aptos", size: 10, color: colors.text };
}

function title(sheet, text, range = "A1:H2") {
  const r = sheet.getRange(range);
  r.merge();
  r.values = [[text]];
  r.format.fill = { color: colors.navy };
  r.format.font = { color: "#FFFFFF", bold: true, size: 18 };
  r.format.horizontalAlignment = "center";
  r.format.verticalAlignment = "center";
  r.format.rowHeightPx = 42;
}

function section(sheet, cellRange, text, fill = colors.teal) {
  const r = sheet.getRange(cellRange);
  r.merge();
  r.values = [[text]];
  r.format.fill = { color: fill };
  r.format.font = { color: "#FFFFFF", bold: true, size: 12 };
  r.format.horizontalAlignment = "center";
  r.format.verticalAlignment = "center";
}

function styleRangeBorder(range) {
  range.format.borders = {
    insideHorizontal: { style: "continuous", color: colors.soft },
    insideVertical: { style: "continuous", color: colors.soft },
    edgeTop: { style: "continuous", color: colors.line },
    edgeBottom: { style: "continuous", color: colors.line },
    edgeLeft: { style: "continuous", color: colors.line },
    edgeRight: { style: "continuous", color: colors.line },
  };
}

function table(sheet, range, name) {
  const t = sheet.tables.add(range, true, name);
  t.style = "TableStyleMedium2";
  t.showFilterButton = true;
  t.showBandedRows = true;
  return t;
}

function card(sheet, labelCell, valueCell, label, formula, color = colors.teal, numberFormat = null) {
  const block = sheet.getRange(`${labelCell}:${valueCell}`);
  styleRangeBorder(block);
  block.format.fill = { color: colors.panel };
  const labelR = sheet.getRange(labelCell);
  labelR.values = [[label]];
  labelR.format.font = { color: colors.muted, bold: true, size: 9 };
  const valueR = sheet.getRange(valueCell);
  valueR.formulas = [[formula]];
  valueR.format.font = { color, bold: true, size: 15 };
  if (numberFormat) valueR.format.numberFormat = [[numberFormat]];
}

function setWidths(sheet, widths) {
  Object.entries(widths).forEach(([col, width]) => {
    sheet.getRange(`${col}:${col}`).format.columnWidthPx = width;
  });
}

function setValidation(range, values) {
  range.dataValidation = { rule: { type: "list", values } };
}

function addStatusFormats(range) {
  [
    ["Customer", colors.green, "#DCFCE7"],
    ["Paid", colors.green, "#DCFCE7"],
    ["Active", colors.green, "#DCFCE7"],
    ["Posted", colors.green, "#DCFCE7"],
    ["Complete", colors.green, "#DCFCE7"],
    ["Completed", colors.green, "#DCFCE7"],
    ["Overdue", colors.red, "#FEE2E2"],
    ["Lost", colors.red, "#FEE2E2"],
    ["Pending", colors.amber, "#FEF3C7"],
    ["Waiting", colors.amber, "#FEF3C7"],
    ["In Progress", colors.blue, "#DBEAFE"],
    ["High", colors.red, "#FEE2E2"],
    ["Medium", colors.amber, "#FEF3C7"],
    ["Low", colors.green, "#DCFCE7"],
  ].forEach(([text, font, fill]) => {
    range.conditionalFormats.add("containsText", {
      text,
      format: { font: { color: font, bold: true }, fill: { color: fill } },
    });
  });
}

for (const sheet of Object.values(ws)) styleSheet(sheet);

// Leads CRM
{
  const s = ws["Leads CRM"];
  title(s, "Enfraa Leads CRM 2026", "A1:M2");
  const headers = ["Lead ID", "Business Name", "Owner Name", "Phone Number", "WhatsApp Number", "District", "Business Type", "Lead Source", "Status", "Last Contact Date", "Follow-up Date", "Priority", "Notes"];
  s.getRange("A4:M4").values = [headers];
  const sample = [
    ["L-0001", "Green Mart", "Afsal", "9876543210", "9876543210", "Malappuram", "Retail", "Shop Visit", "Demo Scheduled", new Date("2026-01-04"), new Date("2026-01-07"), "High", "Needs billing and inventory demo"],
    ["L-0002", "Calicut Traders", "Nisha", "9876543211", "9876543211", "Kozhikode", "Wholesale", "Instagram", "Contacted", new Date("2026-01-05"), new Date("2026-01-09"), "Medium", "Interested in monthly plan"],
    ["L-0003", "Palakkad Textiles", "Ravi", "9876543212", "9876543212", "Palakkad", "Textile", "Partner Referral", "Trial Started", new Date("2026-01-08"), new Date("2026-01-15"), "High", "Trial ending next week"],
  ];
  s.getRange("A5:M7").values = sample;
  table(s, "A4:M204", "LeadsCRM");
  setValidation(s.getRange("I5:I204"), ["New Lead", "Contacted", "Demo Scheduled", "Demo Completed", "Trial Started", "Customer", "Lost"]);
  setValidation(s.getRange("L5:L204"), ["High", "Medium", "Low"]);
  setValidation(s.getRange("H5:H204"), ["Shop Visit", "Instagram", "WhatsApp", "Partner Referral", "Founder Network", "Inbound", "Other"]);
  s.getRange("J5:K204").format.numberFormat = [[dateFmt]];
  addStatusFormats(s.getRange("I5:I204"));
  addStatusFormats(s.getRange("L5:L204"));
  s.freezePanes.freezeRows(4);
  setWidths(s, { A: 90, B: 170, C: 130, D: 120, E: 135, F: 120, G: 130, H: 140, I: 145, J: 120, K: 120, L: 90, M: 260 });
}

// Customers
{
  const s = ws.Customers;
  title(s, "Enfraa Customers", "A1:J2");
  const headers = ["Customer ID", "Business Name", "Contact Person", "Phone", "Plan", "Start Date", "Renewal Date", "Revenue", "Payment Status", "Support Status"];
  s.getRange("A4:J4").values = [headers];
  s.getRange("A5:J7").values = [
    ["C-0001", "Green Mart", "Afsal", "9876543210", "Monthly", new Date("2026-01-10"), new Date("2026-02-10"), 2500, "Paid", "Active"],
    ["C-0002", "Palakkad Textiles", "Ravi", "9876543212", "Yearly", new Date("2026-01-18"), new Date("2027-01-18"), 24000, "Paid", "Active"],
    ["C-0003", "Thrissur Foods", "Meera", "9876543213", "Monthly", new Date("2026-02-01"), new Date("2026-03-01"), 2500, "Pending", "Waiting"],
  ];
  table(s, "A4:J204", "CustomersTable");
  setValidation(s.getRange("E5:E204"), ["Trial", "Monthly", "Yearly", "Custom"]);
  setValidation(s.getRange("I5:I204"), ["Paid", "Pending", "Overdue"]);
  setValidation(s.getRange("J5:J204"), ["Active", "Waiting", "Closed"]);
  s.getRange("F5:G204").format.numberFormat = [[dateFmt]];
  s.getRange("H5:H204").format.numberFormat = [[currencyFmt]];
  addStatusFormats(s.getRange("I5:J204"));
  section(s, "L4:M4", "Customer Revenue");
  s.getRange("L5:M8").values = [["Metric", "Value"], ["Total Revenue", null], ["Paid Revenue", null], ["Customers", null]];
  s.getRange("M6:M8").formulas = [["=SUM(H5:H204)"], ["=SUMIF(I5:I204,\"Paid\",H5:H204)"], ["=COUNTA(A5:A204)"]];
  s.getRange("M6:M7").format.numberFormat = [[currencyFmt], [currencyFmt]];
  styleRangeBorder(s.getRange("L5:M8"));
  s.freezePanes.freezeRows(4);
  setWidths(s, { A: 95, B: 170, C: 135, D: 120, E: 95, F: 115, G: 115, H: 115, I: 125, J: 120, L: 130, M: 130 });
}

// Revenue Tracker
{
  const s = ws["Revenue Tracker"];
  title(s, "Revenue Tracker - ₹1,00,000 Goal", "A1:F2");
  s.getRange("A4:F4").values = [["Date", "Customer", "Revenue Type", "Plan", "Amount", "Payment Status"]];
  s.getRange("A5:F10").values = [
    [new Date("2026-01-10"), "Green Mart", "Monthly", "Monthly", 2500, "Paid"],
    [new Date("2026-01-18"), "Palakkad Textiles", "Yearly", "Yearly", 24000, "Paid"],
    [new Date("2026-02-01"), "Thrissur Foods", "Monthly", "Monthly", 2500, "Pending"],
    [new Date("2026-02-10"), "Kozhikode Traders", "Custom Development", "Custom", 15000, "Paid"],
    [new Date("2026-03-05"), "Ernakulam Retail", "Monthly", "Monthly", 2500, "Paid"],
    [new Date("2026-03-15"), "Kannur Stores", "Trial", "Trial", 0, "Pending"],
  ];
  table(s, "A4:F204", "RevenueTable");
  setValidation(s.getRange("C5:C204"), ["Trial", "Monthly", "Yearly", "Custom Development"]);
  setValidation(s.getRange("D5:D204"), ["Trial", "Monthly", "Yearly", "Custom"]);
  setValidation(s.getRange("F5:F204"), ["Paid", "Pending", "Overdue"]);
  s.getRange("A5:A204").format.numberFormat = [[dateFmt]];
  s.getRange("E5:E204").format.numberFormat = [[currencyFmt]];
  addStatusFormats(s.getRange("F5:F204"));
  section(s, "H4:J4", "Goal Tracker");
  s.getRange("H5:J8").values = [["Goal", "Actual", "Progress"], [100000, null, null], ["Remaining", null, null], ["Paid Revenue", null, null]];
  s.getRange("I6:J8").formulas = [["=SUM(E5:E204)", "=IFERROR(I6/H6,0)"], ["=MAX(0,H6-I6)", ""], ["=SUMIF(F5:F204,\"Paid\",E5:E204)", ""]];
  s.getRange("H6:I8").format.numberFormat = [[currencyFmt, currencyFmt], [currencyFmt, currencyFmt], [currencyFmt, currencyFmt]];
  s.getRange("J6").format.numberFormat = [[pctFmt]];
  s.getRange("K5:K6").values = [["Progress Bar"], [null]];
  s.getRange("K6").formulas = [["=REPT(\"|\",ROUND(J6*20,0))"]];
  s.getRange("K6").format.font = { color: colors.green, bold: true };
  styleRangeBorder(s.getRange("H5:J8"));
  s.getRange("L4:M16").values = [["Month", "Revenue"], ["Jan", null], ["Feb", null], ["Mar", null], ["Apr", null], ["May", null], ["Jun", null], ["Jul", null], ["Aug", null], ["Sep", null], ["Oct", null], ["Nov", null], ["Dec", null]];
  s.getRange("M5:M16").formulas = Array.from({ length: 12 }, (_, i) => [`=SUMIFS($E$5:$E$204,$A$5:$A$204,">="&DATE(2026,${i + 1},1),$A$5:$A$204,"<"&EDATE(DATE(2026,${i + 1},1),1))`]);
  s.getRange("M5:M16").format.numberFormat = [[currencyFmt]];
  styleRangeBorder(s.getRange("L4:M16"));
  s.freezePanes.freezeRows(4);
  setWidths(s, { A: 115, B: 170, C: 155, D: 110, E: 120, F: 125, H: 130, I: 130, J: 115, L: 80, M: 120 });
}

// Partner Management
{
  const s = ws["Partner Management"];
  title(s, "Partner Management", "A1:G2");
  s.getRange("A4:G4").values = [["Partner Name", "Business Type", "Contact Number", "District", "Referrals Sent", "Customers Closed", "Commission Due"]];
  s.getRange("A5:G8").values = [
    ["Kerala Retail Association", "Association", "9876500001", "Malappuram", 12, 2, 3000],
    ["Biz Setup Kerala", "Consultant", "9876500002", "Kozhikode", 8, 1, 1500],
    ["Tech Point", "IT Services", "9876500003", "Ernakulam", 15, 3, 4500],
    ["Billing Expert", "Accountant", "9876500004", "Thrissur", 6, 1, 1500],
  ];
  table(s, "A4:G104", "PartnersTable");
  s.getRange("E5:G104").format.numberFormat = [["0", "0", currencyFmt]];
  section(s, "I4:L4", "Partner Performance Ranking");
  s.getRange("I5:L9").values = [["Rank", "Partner", "Customers", "Commission"], [1, null, null, null], [2, null, null, null], [3, null, null, null], [4, null, null, null]];
  s.getRange("J6:L9").formulas = [
    ["=IFERROR(INDEX(SORTBY($A$5:$G$104,$F$5:$F$104,-1),ROW(A1),1),\"\")", "=IF(J6=\"\",\"\",INDEX(SORTBY($A$5:$G$104,$F$5:$F$104,-1),ROW(A1),6))", "=IF(J6=\"\",\"\",INDEX(SORTBY($A$5:$G$104,$F$5:$F$104,-1),ROW(A1),7))"],
    ["=IFERROR(INDEX(SORTBY($A$5:$G$104,$F$5:$F$104,-1),ROW(A2),1),\"\")", "=IF(J7=\"\",\"\",INDEX(SORTBY($A$5:$G$104,$F$5:$F$104,-1),ROW(A2),6))", "=IF(J7=\"\",\"\",INDEX(SORTBY($A$5:$G$104,$F$5:$F$104,-1),ROW(A2),7))"],
    ["=IFERROR(INDEX(SORTBY($A$5:$G$104,$F$5:$F$104,-1),ROW(A3),1),\"\")", "=IF(J8=\"\",\"\",INDEX(SORTBY($A$5:$G$104,$F$5:$F$104,-1),ROW(A3),6))", "=IF(J8=\"\",\"\",INDEX(SORTBY($A$5:$G$104,$F$5:$F$104,-1),ROW(A3),7))"],
    ["=IFERROR(INDEX(SORTBY($A$5:$G$104,$F$5:$F$104,-1),ROW(A4),1),\"\")", "=IF(J9=\"\",\"\",INDEX(SORTBY($A$5:$G$104,$F$5:$F$104,-1),ROW(A4),6))", "=IF(J9=\"\",\"\",INDEX(SORTBY($A$5:$G$104,$F$5:$F$104,-1),ROW(A4),7))"],
  ];
  s.getRange("L6:L9").format.numberFormat = [[currencyFmt]];
  styleRangeBorder(s.getRange("I5:L9"));
  s.freezePanes.freezeRows(4);
  setWidths(s, { A: 190, B: 130, C: 130, D: 120, E: 115, F: 125, G: 125, I: 60, J: 190, K: 100, L: 120 });
}

// Daily Activity Tracker
{
  const s = ws["Daily Activity Tracker"];
  title(s, "Daily Activity Tracker", "A1:G2");
  s.getRange("A4:G4").values = [["Date", "Shops Visited", "Leads Collected", "Demos Given", "Follow-ups Completed", "Customers Closed", "Revenue Generated"]];
  const daily = Array.from({ length: 14 }, (_, i) => [new Date(2026, 0, i + 1), i % 6 === 6 ? 0 : 5 + (i % 3), 3 + (i % 4), i % 3, 2 + (i % 5), i === 6 || i === 12 ? 1 : 0, i === 6 ? 2500 : i === 12 ? 24000 : 0]);
  s.getRange("A5:G18").values = daily;
  table(s, "A4:G204", "DailyActivityTable");
  s.getRange("A5:A204").format.numberFormat = [[dateFmt]];
  s.getRange("G5:G204").format.numberFormat = [[currencyFmt]];
  section(s, "I4:P4", "Weekly Summary");
  s.getRange("I5:P17").values = [["Week", "Start", "End", "Visits", "Leads", "Demos", "Customers", "Revenue"]];
  for (let i = 0; i < 12; i++) {
    const row = 6 + i;
    s.getRange(`I${row}:P${row}`).formulas = [[
      `="W"&${i + 1}`,
      `=DATE(2026,1,1)+(${i}*7)`,
      `=K${row}+6`,
      `=SUMIFS($B$5:$B$204,$A$5:$A$204,">="&J${row},$A$5:$A$204,"<="&K${row})`,
      `=SUMIFS($C$5:$C$204,$A$5:$A$204,">="&J${row},$A$5:$A$204,"<="&K${row})`,
      `=SUMIFS($D$5:$D$204,$A$5:$A$204,">="&J${row},$A$5:$A$204,"<="&K${row})`,
      `=SUMIFS($F$5:$F$204,$A$5:$A$204,">="&J${row},$A$5:$A$204,"<="&K${row})`,
      `=SUMIFS($G$5:$G$204,$A$5:$A$204,">="&J${row},$A$5:$A$204,"<="&K${row})`,
    ]];
  }
  s.getRange("J6:K17").format.numberFormat = [[dateFmt]];
  s.getRange("P6:P17").format.numberFormat = [[currencyFmt]];
  styleRangeBorder(s.getRange("I5:P17"));
  s.getRange("R5:U17").formulas = [
    ["=\"Week\"", "=\"Visits\"", "=\"Leads\"", "=\"Revenue\""],
    ...Array.from({ length: 12 }, (_, i) => [`=I${i + 6}`, `=L${i + 6}`, `=M${i + 6}`, `=P${i + 6}`]),
  ];
  s.freezePanes.freezeRows(4);
  setWidths(s, { A: 115, B: 105, C: 110, D: 95, E: 145, F: 125, G: 135, I: 70, J: 100, K: 100, L: 80, M: 80, N: 80, O: 95, P: 115 });
}

// 30-Day Growth Plan
{
  const s = ws["30-Day Growth Plan"];
  title(s, "30-Day Growth Plan", "A1:H2");
  s.getRange("A4:H4").values = [["Week", "Focus", "Target", "Metric", "Goal", "Actual", "Completion %", "Status"]];
  const rows = [
    ["Week 1", "Groundwork", "30 Shop Visits", "Shop Visits", 30, 0, null, "Not Started"],
    ["Week 1", "Groundwork", "30 Leads", "Leads", 30, 0, null, "Not Started"],
    ["Week 1", "Groundwork", "7 Reels", "Reels", 7, 0, null, "Not Started"],
    ["Week 2", "Sales Activation", "30 More Visits", "Shop Visits", 30, 0, null, "Not Started"],
    ["Week 2", "Sales Activation", "10 Demos", "Demos", 10, 0, null, "Not Started"],
    ["Week 2", "Sales Activation", "5 Trials", "Trials", 5, 0, null, "Not Started"],
    ["Week 3", "Conversion", "Customer Follow-up", "Follow-ups", 30, 0, null, "Not Started"],
    ["Week 3", "Conversion", "Testimonials", "Testimonials", 3, 0, null, "Not Started"],
    ["Week 3", "Conversion", "3 Customers", "Customers", 3, 0, null, "Not Started"],
    ["Week 4", "Scale", "Partnership Outreach", "Partner Outreach", 20, 0, null, "Not Started"],
    ["Week 4", "Scale", "5 Customers", "Customers", 5, 0, null, "Not Started"],
    ["Week 4", "Scale", "2 Partners", "Partners", 2, 0, null, "Not Started"],
  ];
  s.getRange("A5:H16").values = rows;
  s.getRange("G5:G16").formulas = Array.from({ length: 12 }, (_, i) => [`=IFERROR(F${i + 5}/E${i + 5},0)`]);
  s.getRange("G5:G16").format.numberFormat = [[pctFmt]];
  s.getRange("I4:I16").values = [["Progress Bar"], ...Array.from({ length: 12 }, () => [null])];
  s.getRange("I5:I16").formulas = Array.from({ length: 12 }, (_, i) => [`=REPT(\"|\",ROUND(G${i + 5}*20,0))`]);
  s.getRange("I5:I16").format.font = { color: colors.teal, bold: true };
  setValidation(s.getRange("H5:H16"), ["Not Started", "In Progress", "Complete", "Blocked"]);
  addStatusFormats(s.getRange("H5:H16"));
  table(s, "A4:H16", "GrowthPlan30Table");
  section(s, "J4:K4", "Overall Progress");
  s.getRange("J5:K7").values = [["Metric", "Value"], ["Average Completion", null], ["Completed Tasks", null]];
  s.getRange("K6:K7").formulas = [["=AVERAGE(G5:G16)"], ["=COUNTIF(H5:H16,\"Complete\")"]];
  s.getRange("K6").format.numberFormat = [[pctFmt]];
  styleRangeBorder(s.getRange("J5:K7"));
  s.freezePanes.freezeRows(4);
  setWidths(s, { A: 80, B: 150, C: 175, D: 125, E: 80, F: 80, G: 120, H: 115, J: 150, K: 125 });
}

// 90-Day Growth Roadmap
{
  const s = ws["90-Day Growth Roadmap"];
  title(s, "90-Day Growth Roadmap", "A1:H2");
  s.getRange("A4:H4").values = [["Month", "Theme", "Target", "Metric", "Goal", "Actual", "Completion %", "Status"]];
  const rows = [
    ["Month 1", "Trust Building", "150 Shop Visits", "Shop Visits", 150, 0, null, "Not Started"],
    ["Month 1", "Trust Building", "100 Leads", "Leads", 100, 0, null, "Not Started"],
    ["Month 1", "Trust Building", "10 Demos", "Demos", 10, 0, null, "Not Started"],
    ["Month 1", "Trust Building", "3 Customers", "Customers", 3, 0, null, "Not Started"],
    ["Month 2", "Customer Acquisition", "30 Demos", "Demos", 30, 0, null, "Not Started"],
    ["Month 2", "Customer Acquisition", "10 Customers", "Customers", 10, 0, null, "Not Started"],
    ["Month 3", "Kerala Expansion", "20 Customers", "Customers", 20, 0, null, "Not Started"],
    ["Month 3", "Kerala Expansion", "₹1,00,000 Revenue", "Revenue", 100000, 0, null, "Not Started"],
    ["Month 3", "Kerala Expansion", "Presence in 5 Districts", "Districts", 5, 0, null, "Not Started"],
  ];
  s.getRange("A5:H13").values = rows;
  s.getRange("G5:G13").formulas = Array.from({ length: 9 }, (_, i) => [`=IFERROR(F${i + 5}/E${i + 5},0)`]);
  s.getRange("G5:G13").format.numberFormat = [[pctFmt]];
  s.getRange("I4:I13").values = [["Progress Bar"], ...Array.from({ length: 9 }, () => [null])];
  s.getRange("I5:I13").formulas = Array.from({ length: 9 }, (_, i) => [`=REPT(\"|\",ROUND(G${i + 5}*20,0))`]);
  s.getRange("I5:I13").format.font = { color: colors.indigo, bold: true };
  s.getRange("E12:F12").format.numberFormat = [[currencyFmt, currencyFmt]];
  setValidation(s.getRange("H5:H13"), ["Not Started", "In Progress", "Complete", "Blocked"]);
  addStatusFormats(s.getRange("H5:H13"));
  table(s, "A4:H13", "GrowthRoadmap90Table");
  s.getRange("J22:K31").formulas = [
    ["=\"Target\"", "=\"Completion\""],
    ...Array.from({ length: 9 }, (_, i) => [`=C${i + 5}`, `=G${i + 5}`]),
  ];
  s.freezePanes.freezeRows(4);
  setWidths(s, { A: 90, B: 170, C: 190, D: 115, E: 95, F: 95, G: 120, H: 115 });
}

// Instagram Content Calendar
{
  const s = ws["Instagram Content Calendar"];
  title(s, "Instagram 30-Day Reel Calendar", "A1:G2");
  s.getRange("A4:G4").values = [["Date", "Content Topic", "Script Status", "Recording Status", "Posted Status", "Views", "Leads Generated"]];
  const cats = ["Business Tips", "Inventory Management", "Billing Tips", "Employee Tracking", "Profit Tracking", "Customer Stories", "Founder Journey", "Product Demo"];
  const rows = Array.from({ length: 30 }, (_, i) => [new Date(2026, 0, i + 1), cats[i % cats.length], "Not Started", "Not Started", "Not Posted", 0, 0]);
  s.getRange("A5:G34").values = rows;
  table(s, "A4:G34", "InstagramCalendarTable");
  s.getRange("A5:A34").format.numberFormat = [[dateFmt]];
  setValidation(s.getRange("B5:B34"), cats);
  setValidation(s.getRange("C5:E34"), ["Not Started", "Drafted", "Recorded", "Edited", "Scheduled", "Posted", "Complete"]);
  addStatusFormats(s.getRange("C5:E34"));
  section(s, "I4:J4", "Instagram Summary");
  s.getRange("I5:J9").values = [["Metric", "Value"], ["Reels Posted", null], ["Total Views", null], ["Leads Generated", null], ["Lead Rate", null]];
  s.getRange("J6:J9").formulas = [["=COUNTIF(E5:E34,\"Posted\")+COUNTIF(E5:E34,\"Complete\")"], ["=SUM(F5:F34)"], ["=SUM(G5:G34)"], ["=IFERROR(J8/J7,0)"]];
  s.getRange("J9").format.numberFormat = [[pctFmt]];
  styleRangeBorder(s.getRange("I5:J9"));
  s.freezePanes.freezeRows(4);
  setWidths(s, { A: 110, B: 190, C: 125, D: 135, E: 120, F: 90, G: 125, I: 130, J: 110 });
}

// Testimonials
{
  const s = ws.Testimonials;
  title(s, "Customer Testimonials", "A1:F2");
  s.getRange("A4:F4").values = [["Customer Name", "Business Name", "Testimonial Type", "Review", "Date", "Link"]];
  s.getRange("A5:F7").values = [
    ["Afsal", "Green Mart", "Text", "Enfraa helped us track billing and inventory in one place.", new Date("2026-01-25"), ""],
    ["Ravi", "Palakkad Textiles", "Video", "Inventory visibility improved after switching to Enfraa.", new Date("2026-02-05"), ""],
    ["Meera", "Thrissur Foods", "Screenshot", "The daily reports make follow-up easier.", new Date("2026-02-12"), ""],
  ];
  table(s, "A4:F104", "TestimonialsTable");
  setValidation(s.getRange("C5:C104"), ["Text", "Video", "Screenshot"]);
  s.getRange("D5:D104").format.wrapText = true;
  s.getRange("E5:E104").format.numberFormat = [[dateFmt]];
  s.freezePanes.freezeRows(4);
  setWidths(s, { A: 140, B: 170, C: 135, D: 360, E: 110, F: 230 });
}

// Kerala Expansion Tracker
{
  const s = ws["Kerala Expansion Tracker"];
  title(s, "Kerala Expansion Tracker", "A1:F2");
  s.getRange("A4:F4").values = [["District", "Leads", "Demos", "Customers", "Partners", "Revenue"]];
  const districts = ["Malappuram", "Kozhikode", "Thrissur", "Ernakulam", "Palakkad", "Kannur", "Kottayam", "Alappuzha"];
  s.getRange("A5:F12").values = districts.map((d, i) => [d, [25, 18, 10, 12, 20, 8, 5, 4][i], [5, 4, 2, 3, 4, 1, 0, 0][i], [2, 1, 1, 1, 1, 0, 0, 0][i], [1, 1, 1, 1, 1, 0, 0, 0][i], [26500, 2500, 2500, 2500, 24000, 0, 0, 0][i]]);
  table(s, "A4:F12", "KeralaExpansionTable");
  s.getRange("F5:F12").format.numberFormat = [[currencyFmt]];
  section(s, "H4:K4", "District Leaderboard");
  s.getRange("H5:K13").values = [["Rank", "District", "Customers", "Revenue"], ...Array.from({ length: 8 }, (_, i) => [i + 1, null, null, null])];
  for (let i = 0; i < 8; i++) {
    const r = 6 + i;
    s.getRange(`I${r}:K${r}`).formulas = [[
      `=IFERROR(INDEX(SORTBY($A$5:$F$12,$D$5:$D$12,-1,$F$5:$F$12,-1),ROW(A${i + 1}),1),"")`,
      `=IF(I${r}="","",INDEX(SORTBY($A$5:$F$12,$D$5:$D$12,-1,$F$5:$F$12,-1),ROW(A${i + 1}),4))`,
      `=IF(I${r}="","",INDEX(SORTBY($A$5:$F$12,$D$5:$D$12,-1,$F$5:$F$12,-1),ROW(A${i + 1}),6))`,
    ]];
  }
  s.getRange("K6:K13").format.numberFormat = [[currencyFmt]];
  styleRangeBorder(s.getRange("H5:K13"));
  s.freezePanes.freezeRows(4);
  setWidths(s, { A: 130, B: 90, C: 90, D: 100, E: 95, F: 115, H: 60, I: 130, J: 100, K: 115 });
}

// KPI Dashboard
{
  const s = ws["KPI Dashboard"];
  title(s, "Enfraa Growth OS 2026 - KPI Dashboard", "A1:L2");
  section(s, "A4:D4", "Revenue KPIs", colors.teal);
  card(s, "A5", "A6", "Total Revenue", "='Revenue Tracker'!I6", colors.green, currencyFmt);
  card(s, "B5", "B6", "Monthly Revenue", "=SUMIFS('Revenue Tracker'!$E$5:$E$204,'Revenue Tracker'!$A$5:$A$204,\">=\"&EOMONTH(TODAY(),-1)+1,'Revenue Tracker'!$A$5:$A$204,\"<=\"&EOMONTH(TODAY(),0))", colors.teal, currencyFmt);
  card(s, "C5", "C6", "Yearly Revenue", "=SUMIFS('Revenue Tracker'!$E$5:$E$204,'Revenue Tracker'!$A$5:$A$204,\">=\"&DATE(2026,1,1),'Revenue Tracker'!$A$5:$A$204,\"<\"&DATE(2027,1,1))", colors.blue, currencyFmt);
  card(s, "D5", "D6", "Remaining to ₹1,00,000", "=MAX(0,100000-A6)", colors.amber, currencyFmt);
  s.getRange("A8:D8").values = [["Revenue Goal Progress", null, null, null]];
  s.getRange("A9:D9").merge();
  s.getRange("A9").formulas = [["=IFERROR(A6/100000,0)"]];
  s.getRange("A9").format.numberFormat = [[pctFmt]];
  s.getRange("A10:D10").merge();
  s.getRange("A10").formulas = [["=REPT(\"|\",ROUND(A9*30,0))"]];
  s.getRange("A10").format.font = { color: colors.green, bold: true, size: 14 };
  styleRangeBorder(s.getRange("A8:D9"));

  section(s, "F4:J4", "Sales KPIs", colors.indigo);
  card(s, "F5", "F6", "Total Leads", "=COUNTA('Leads CRM'!$A$5:$A$204)", colors.indigo, "0");
  card(s, "G5", "G6", "Total Demos", "=COUNTIF('Leads CRM'!$I$5:$I$204,\"Demo Scheduled\")+COUNTIF('Leads CRM'!$I$5:$I$204,\"Demo Completed\")", colors.blue, "0");
  card(s, "H5", "H6", "Total Trials", "=COUNTIF('Leads CRM'!$I$5:$I$204,\"Trial Started\")", colors.purple, "0");
  card(s, "I5", "I6", "Paying Customers", "=COUNTA(Customers!$A$5:$A$204)", colors.green, "0");
  card(s, "J5", "J6", "Conversion Rate", "=IFERROR(I6/F6,0)", colors.teal, pctFmt);

  section(s, "A12:C12", "Marketing KPIs", colors.blue);
  card(s, "A13", "A14", "Instagram Followers", "=1500*'Goals Dashboard'!D12", colors.blue, "0");
  card(s, "B13", "B14", "Reels Posted", "=COUNTIF('Instagram Content Calendar'!$E$5:$E$34,\"Posted\")+COUNTIF('Instagram Content Calendar'!$E$5:$E$34,\"Complete\")", colors.teal, "0");
  card(s, "C13", "C14", "IG Leads Generated", "=SUM('Instagram Content Calendar'!$G$5:$G$34)", colors.green, "0");

  section(s, "F12:H12", "Partnership KPIs", colors.purple);
  card(s, "F13", "F14", "Total Partners", "=COUNTA('Partner Management'!$A$5:$A$104)", colors.purple, "0");
  card(s, "G13", "G14", "Partner Leads", "=SUM('Partner Management'!$E$5:$E$104)", colors.blue, "0");
  card(s, "H13", "H14", "Partner Customers", "=SUM('Partner Management'!$F$5:$F$104)", colors.green, "0");

  s.getRange("A17:B29").formulas = [
    ["=\"Month\"", "=\"Revenue\""],
    ["='Revenue Tracker'!L5", "='Revenue Tracker'!M5"],
    ["='Revenue Tracker'!L6", "='Revenue Tracker'!M6"],
    ["='Revenue Tracker'!L7", "='Revenue Tracker'!M7"],
    ["='Revenue Tracker'!L8", "='Revenue Tracker'!M8"],
    ["='Revenue Tracker'!L9", "='Revenue Tracker'!M9"],
    ["='Revenue Tracker'!L10", "='Revenue Tracker'!M10"],
    ["='Revenue Tracker'!L11", "='Revenue Tracker'!M11"],
    ["='Revenue Tracker'!L12", "='Revenue Tracker'!M12"],
    ["='Revenue Tracker'!L13", "='Revenue Tracker'!M13"],
    ["='Revenue Tracker'!L14", "='Revenue Tracker'!M14"],
    ["='Revenue Tracker'!L15", "='Revenue Tracker'!M15"],
    ["='Revenue Tracker'!L16", "='Revenue Tracker'!M16"],
  ];
  s.getRange("A17:B29").format.fill = { color: "#EEF2FF" };
  styleRangeBorder(s.getRange("A17:B29"));
  setWidths(s, { A: 145, B: 145, C: 145, D: 160, F: 145, G: 145, H: 145, I: 145, J: 145 });
}

// Goals Dashboard
{
  const s = ws["Goals Dashboard"];
  title(s, "Goals Dashboard", "A1:D2");
  s.getRange("A4:D4").values = [["Goal", "Target", "Actual", "Progress"]];
  s.getRange("A5:D10").values = [
    ["Revenue Goal", 100000, null, null],
    ["Customer Goal", 20, null, null],
    ["Lead Goal", 100, null, null],
    ["Demo Goal", 30, null, null],
    ["Partner Goal", 20, null, null],
    ["Instagram Goal", 1500, 0, null],
  ];
  s.getRange("C5:C10").formulas = [
    ["='Revenue Tracker'!I6"],
    ["=COUNTA(Customers!$A$5:$A$204)"],
    ["=COUNTA('Leads CRM'!$A$5:$A$204)"],
    ["=COUNTIF('Leads CRM'!$I$5:$I$204,\"Demo Scheduled\")+COUNTIF('Leads CRM'!$I$5:$I$204,\"Demo Completed\")"],
    ["=COUNTA('Partner Management'!$A$5:$A$104)"],
    ["=0"],
  ];
  s.getRange("D5:D10").formulas = Array.from({ length: 6 }, (_, i) => [`=IFERROR(C${i + 5}/B${i + 5},0)`]);
  s.getRange("E4:E10").values = [["Progress Bar"], ...Array.from({ length: 6 }, () => [null])];
  s.getRange("E5:E10").formulas = Array.from({ length: 6 }, (_, i) => [`=REPT(\"|\",ROUND(D${i + 5}*20,0))`]);
  s.getRange("E5:E10").format.font = { color: colors.green, bold: true };
  s.getRange("B5:C5").format.numberFormat = [[currencyFmt, currencyFmt]];
  s.getRange("D5:D10").format.numberFormat = [[pctFmt]];
  table(s, "A4:D10", "GoalsDashboardTable");
  section(s, "F4:H4", "Execution Snapshot");
  s.getRange("F5:H10").values = [["Area", "Current", "Target"], ["Revenue", null, 100000], ["Customers", null, 20], ["Leads", null, 100], ["Demos", null, 30], ["Partners", null, 20]];
  s.getRange("G6:G10").formulas = [["=C5"], ["=C6"], ["=C7"], ["=C8"], ["=C9"]];
  s.getRange("G6:H6").format.numberFormat = [[currencyFmt, currencyFmt]];
  styleRangeBorder(s.getRange("F5:H10"));
  setWidths(s, { A: 160, B: 110, C: 110, D: 140, F: 130, G: 110, H: 110 });
}

// Global formatting
for (const sheet of Object.values(ws)) {
  sheet.getRange("A4:Z4").format.fill = { color: colors.teal };
  sheet.getRange("A4:Z4").format.font = { color: "#FFFFFF", bold: true };
  sheet.getRange("A4:Z4").format.verticalAlignment = "center";
  sheet.getRange("A4:Z4").format.rowHeightPx = 26;
}

await fs.mkdir(outputDir, { recursive: true });

const dashboardCheck = await wb.inspect({
  kind: "table,formula",
  range: "'KPI Dashboard'!A1:L32",
  include: "values,formulas",
  tableMaxRows: 20,
  tableMaxCols: 12,
  maxChars: 6000,
});
console.log(dashboardCheck.ndjson);

const errors = await wb.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  summary: "final formula error scan",
  maxChars: 4000,
});
console.log(errors.ndjson);

for (const name of sheets) {
  const preview = await wb.render({ sheetName: name, autoCrop: "all", scale: 1, format: "png" });
  const bytes = new Uint8Array(await preview.arrayBuffer());
  console.log(`${name}: rendered ${bytes.length} bytes`);
}

const drawings = await wb.inspect({ kind: "drawing", maxChars: 12000 });
console.log(drawings.ndjson);

const xlsx = await SpreadsheetFile.exportXlsx(wb);
await xlsx.save(outputPath);
console.log(`Saved ${outputPath}`);
