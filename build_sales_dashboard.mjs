import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const rootDir = path.resolve(__dirname, "..");
const outputDir = path.join(rootDir, "outputs");
await fs.mkdir(outputDir, { recursive: true });

const workbook = Workbook.create();
const dashboard = workbook.worksheets.add("Dashboard");
const data = workbook.worksheets.add("Sales_Data");
const analysis = workbook.worksheets.add("Analysis");

for (const sheet of [dashboard, data, analysis]) {
  sheet.showGridLines = false;
}

const products = [
  { name: "Laptop Pro", category: "Electronics", price: 820, cost: 610 },
  { name: "Smart Watch", category: "Electronics", price: 160, cost: 92 },
  { name: "Wireless Headphones", category: "Electronics", price: 95, cost: 54 },
  { name: "Office Chair", category: "Furniture", price: 210, cost: 132 },
  { name: "Standing Desk", category: "Furniture", price: 420, cost: 285 },
  { name: "Coffee Maker", category: "Appliances", price: 135, cost: 82 },
  { name: "Air Purifier", category: "Appliances", price: 240, cost: 158 },
  { name: "Backpack", category: "Accessories", price: 58, cost: 31 },
];
const regions = ["North", "South", "East", "West"];
const channels = ["Online", "Retail", "Partner"];
const salesReps = ["Asha", "Ravi", "Meera", "Kiran", "Nila", "Vikram"];
const monthlyMultiplier = [0.88, 0.94, 1.02, 1.08, 1.14, 1.21];

const rows = [];
let orderId = 1001;
for (let month = 0; month < 6; month++) {
  for (let productIndex = 0; productIndex < products.length; productIndex++) {
    for (let regionIndex = 0; regionIndex < regions.length; regionIndex++) {
      const product = products[productIndex];
      const channel = channels[(month + productIndex + regionIndex) % channels.length];
      const units = Math.round((18 + productIndex * 3 + regionIndex * 5) * monthlyMultiplier[month]);
      const discount = ((month + productIndex + regionIndex) % 5) * 0.015;
      const date = new Date(2026, month, 3 + ((productIndex * 3 + regionIndex * 4) % 24));
      rows.push([
        `ORD-${orderId++}`,
        date,
        date.toLocaleString("en-US", { month: "short" }),
        regions[regionIndex],
        channel,
        product.category,
        product.name,
        salesReps[(productIndex + regionIndex + month) % salesReps.length],
        units,
        product.price,
        discount,
        product.cost,
        null,
        null,
        null,
      ]);
    }
  }
}

const headers = [
  "Order ID",
  "Order Date",
  "Month",
  "Region",
  "Channel",
  "Category",
  "Product",
  "Sales Rep",
  "Units Sold",
  "Unit Price",
  "Discount %",
  "Unit Cost",
  "Revenue",
  "Cost",
  "Profit",
];
data.getRangeByIndexes(0, 0, 1, headers.length).values = [headers];
data.getRangeByIndexes(1, 0, rows.length, headers.length).values = rows;
data.getRange(`M2`).formulas = [["=I2*J2*(1-K2)"]];
data.getRange(`M2:M${rows.length + 1}`).fillDown();
data.getRange(`N2`).formulas = [["=I2*L2"]];
data.getRange(`N2:N${rows.length + 1}`).fillDown();
data.getRange(`O2`).formulas = [["=M2-N2"]];
data.getRange(`O2:O${rows.length + 1}`).fillDown();

const dataTable = data.tables.add(`A1:O${rows.length + 1}`, true, "SalesData");
dataTable.style = "TableStyleMedium2";
data.freezePanes.freezeRows(1);
data.getRange("A1:O1").format = {
  fill: "#1F4E79",
  font: { bold: true, color: "#FFFFFF" },
};
data.getRange(`B2:B${rows.length + 1}`).setNumberFormat("dd-mmm-yyyy");
data.getRange(`J2:J${rows.length + 1}`).format.numberFormat = "$#,##0";
data.getRange(`K2:K${rows.length + 1}`).format.numberFormat = "0.0%";
data.getRange(`L2:O${rows.length + 1}`).format.numberFormat = "$#,##0";
data.getRange(`I2:I${rows.length + 1}`).format.numberFormat = "#,##0";
data.getRange("A:O").format.autofitColumns();

analysis.getRange("A1").values = [["Monthly Revenue Trend"]];
analysis.getRange("A2:E8").values = [
  ["Month", "Revenue", "Profit", "Units Sold", "Orders"],
  ["Jan", null, null, null, null],
  ["Feb", null, null, null, null],
  ["Mar", null, null, null, null],
  ["Apr", null, null, null, null],
  ["May", null, null, null, null],
  ["Jun", null, null, null, null],
];
analysis.getRange("B3").formulas = [["=SUMIF(Sales_Data!$C$2:$C$193,A3,Sales_Data!$M$2:$M$193)"]];
analysis.getRange("B3:B8").fillDown();
analysis.getRange("C3").formulas = [["=SUMIF(Sales_Data!$C$2:$C$193,A3,Sales_Data!$O$2:$O$193)"]];
analysis.getRange("C3:C8").fillDown();
analysis.getRange("D3").formulas = [["=SUMIF(Sales_Data!$C$2:$C$193,A3,Sales_Data!$I$2:$I$193)"]];
analysis.getRange("D3:D8").fillDown();
analysis.getRange("E3").formulas = [["=COUNTIF(Sales_Data!$C$2:$C$193,A3)"]];
analysis.getRange("E3:E8").fillDown();

analysis.getRange("G1").values = [["Top Products"]];
analysis.getRange("G2:J10").values = [
  ["Product", "Revenue", "Profit", "Units Sold"],
  ...products.map((p) => [p.name, null, null, null]),
];
analysis.getRange("H3").formulas = [["=SUMIF(Sales_Data!$G$2:$G$193,G3,Sales_Data!$M$2:$M$193)"]];
analysis.getRange("H3:H10").fillDown();
analysis.getRange("I3").formulas = [["=SUMIF(Sales_Data!$G$2:$G$193,G3,Sales_Data!$O$2:$O$193)"]];
analysis.getRange("I3:I10").fillDown();
analysis.getRange("J3").formulas = [["=SUMIF(Sales_Data!$G$2:$G$193,G3,Sales_Data!$I$2:$I$193)"]];
analysis.getRange("J3:J10").fillDown();

analysis.getRange("L1").values = [["Region Summary"]];
analysis.getRange("L2:O6").values = [
  ["Region", "Revenue", "Profit", "Orders"],
  ["North", null, null, null],
  ["South", null, null, null],
  ["East", null, null, null],
  ["West", null, null, null],
];
analysis.getRange("M3").formulas = [["=SUMIF(Sales_Data!$D$2:$D$193,L3,Sales_Data!$M$2:$M$193)"]];
analysis.getRange("M3:M6").fillDown();
analysis.getRange("N3").formulas = [["=SUMIF(Sales_Data!$D$2:$D$193,L3,Sales_Data!$O$2:$O$193)"]];
analysis.getRange("N3:N6").fillDown();
analysis.getRange("O3").formulas = [["=COUNTIF(Sales_Data!$D$2:$D$193,L3)"]];
analysis.getRange("O3:O6").fillDown();

analysis.getRange("A1:O1").format = {
  fill: "#0F766E",
  font: { bold: true, color: "#FFFFFF", size: 12 },
};
analysis.getRange("A2:E2").format = analysis.getRange("G2:J2").format = analysis.getRange("L2:O2").format = {
  fill: "#D9EAF7",
  font: { bold: true, color: "#17324D" },
};
analysis.getRange("B3:C8").format.numberFormat = "$#,##0";
analysis.getRange("H3:I10").format.numberFormat = "$#,##0";
analysis.getRange("M3:N6").format.numberFormat = "$#,##0";
analysis.getRange("D3:D8").format.numberFormat = "#,##0";
analysis.getRange("J3:J10").format.numberFormat = "#,##0";
analysis.getRange("A:O").format.autofitColumns();

dashboard.getRange("A1:N2").merge();
dashboard.getRange("A1").values = [["Sales & Revenue Analysis Dashboard"]];
dashboard.getRange("A3:N3").merge();
dashboard.getRange("A3").values = [["Interactive-ready Excel dashboard for KPI tracking, revenue trends, and top product analysis"]];
dashboard.getRange("A1:N3").format = {
  fill: "#17324D",
  font: { color: "#FFFFFF" },
};
dashboard.getRange("A1").format.font = { bold: true, color: "#FFFFFF", size: 22 };
dashboard.getRange("A3").format.font = { color: "#D9EAF7", size: 10 };

dashboard.getRange("A5:C5").merge();
dashboard.getRange("A6:C7").merge();
dashboard.getRange("D5:F5").merge();
dashboard.getRange("D6:F7").merge();
dashboard.getRange("G5:I5").merge();
dashboard.getRange("G6:I7").merge();
dashboard.getRange("J5:L5").merge();
dashboard.getRange("J6:L7").merge();
dashboard.getRange("A5").values = [["Total Revenue"]];
dashboard.getRange("D5").values = [["Total Profit"]];
dashboard.getRange("G5").values = [["Units Sold"]];
dashboard.getRange("J5").values = [["Orders"]];
dashboard.getRange("A5:L7").format = {
  fill: "#F7FAFC",
  font: { bold: true, color: "#17324D", size: 13 },
  borders: { preset: "outside", style: "thin", color: "#C9D6E2" },
  wrapText: true,
};

dashboard.getRange("A9:F15").values = [
  ["Month", "Revenue", "Profit", "Units Sold", "Orders", "Profit Margin"],
  ["Jan", null, null, null, null, null],
  ["Feb", null, null, null, null, null],
  ["Mar", null, null, null, null, null],
  ["Apr", null, null, null, null, null],
  ["May", null, null, null, null, null],
  ["Jun", null, null, null, null, null],
];
dashboard.getRange("B10:E15").formulas = Array.from({ length: 6 }, (_, i) => [
  `=Analysis!B${i + 3}`,
  `=Analysis!C${i + 3}`,
  `=Analysis!D${i + 3}`,
  `=Analysis!E${i + 3}`,
]);
dashboard.getRange("F10").formulas = [["=C10/B10"]];
dashboard.getRange("F10:F15").fillDown();
dashboard.getRange("M9:N15").values = [
  ["Month", "Units Sold"],
  ["Jan", null],
  ["Feb", null],
  ["Mar", null],
  ["Apr", null],
  ["May", null],
  ["Jun", null],
];
dashboard.getRange("N10:N15").formulas = Array.from({ length: 6 }, (_, i) => [`=D${i + 10}`]);
dashboard.getRange("M9:N15").format = { font: { color: "#FFFFFF" } };

dashboard.getRange("H9:K17").values = [
  ["Product", "Revenue", "Profit", "Units Sold"],
  ...products.map((p) => [p.name, null, null, null]),
];
dashboard.getRange("I10:K17").formulas = products.map((_, i) => [
  `=Analysis!H${i + 3}`,
  `=Analysis!I${i + 3}`,
  `=Analysis!J${i + 3}`,
]);

dashboard.getRange("A19:D23").values = [
  ["Region", "Revenue", "Profit", "Orders"],
  ["North", null, null, null],
  ["South", null, null, null],
  ["East", null, null, null],
  ["West", null, null, null],
];
dashboard.getRange("B20:D23").formulas = regions.map((_, i) => [
  `=Analysis!M${i + 3}`,
  `=Analysis!N${i + 3}`,
  `=Analysis!O${i + 3}`,
]);

dashboard.getRange("F19:L23").values = [
  ["Business Insights", "", "", "", "", "", ""],
  ["Revenue increased month by month, with June as the strongest period.", "", "", "", "", "", ""],
  ["Laptop Pro and Standing Desk are major revenue contributors.", "", "", "", "", "", ""],
  ["West and East regions show stronger sales volume in the sample data.", "", "", "", "", "", ""],
  ["Recommended action: focus promotions on high-margin products and monitor discounts.", "", "", "", "", "", ""],
];
dashboard.getRange("F19:L19").merge();
dashboard.getRange("F20:L20").merge();
dashboard.getRange("F21:L21").merge();
dashboard.getRange("F22:L22").merge();
dashboard.getRange("F23:L23").merge();

dashboard.getRange("A9:F9").format = dashboard.getRange("H9:K9").format = dashboard.getRange("A19:D19").format = dashboard.getRange("F19:L19").format = {
  fill: "#0F766E",
  font: { bold: true, color: "#FFFFFF" },
};
dashboard.getRange("A9:F15").format.borders = { preset: "all", style: "thin", color: "#D5DEE8" };
dashboard.getRange("H9:K17").format.borders = { preset: "all", style: "thin", color: "#D5DEE8" };
dashboard.getRange("A19:D23").format.borders = { preset: "all", style: "thin", color: "#D5DEE8" };
dashboard.getRange("F19:L23").format.borders = { preset: "outside", style: "thin", color: "#D5DEE8" };
dashboard.getRange("B10:C15").format.numberFormat = "$#,##0";
dashboard.getRange("F10:F15").format.numberFormat = "0.0%";
dashboard.getRange("I10:J17").format.numberFormat = "$#,##0";
dashboard.getRange("B20:C23").format.numberFormat = "$#,##0";
dashboard.getRange("D10:E15").format.numberFormat = "#,##0";
dashboard.getRange("K10:K17").format.numberFormat = "#,##0";
dashboard.getRange("D20:D23").format.numberFormat = "#,##0";
dashboard.getRange("A:O").format.autofitColumns();
dashboard.getRange("A1:N24").format.rowHeightPx = 24;
dashboard.freezePanes.freezeRows(8);

const revenueChart = dashboard.charts.add("line", dashboard.getRange("A9:C15"));
revenueChart.title = "Revenue and Profit Trend";
revenueChart.hasLegend = true;
revenueChart.xAxis = { axisType: "textAxis" };
revenueChart.yAxis = { numberFormatCode: "$#,##0" };
revenueChart.setPosition("A25", "G41");

const productChart = dashboard.charts.add("bar", dashboard.getRange("H9:I17"));
productChart.title = "Revenue by Product";
productChart.hasLegend = false;
productChart.yAxis = { numberFormatCode: "$#,##0" };
productChart.setPosition("H25", "N41");

const regionChart = dashboard.charts.add("doughnut", dashboard.getRange("A19:B23"));
regionChart.title = "Revenue Share by Region";
regionChart.hasLegend = true;
regionChart.setPosition("A42", "G58");

const unitChart = dashboard.charts.add("bar", dashboard.getRange("M9:N15"));
unitChart.title = "Units Sold by Month";
unitChart.hasLegend = false;
unitChart.xAxis = { axisType: "textAxis" };
unitChart.setPosition("H42", "N58");

const kpiFormulaCells = [
  ["A6", "=SUM(Sales_Data!M2:M193)"],
  ["D6", "=SUM(Sales_Data!O2:O193)"],
  ["G6", "=SUM(Sales_Data!I2:I193)"],
  ["J6", "=COUNTA(Sales_Data!A2:A193)"],
];
for (const [cell, formula] of kpiFormulaCells) {
  dashboard.getRange(cell).formulas = [[formula]];
}
dashboard.getRange("A6:D6").format.numberFormat = "$#,##0";
dashboard.getRange("G6:J6").format.numberFormat = "#,##0";

const errorScan = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 100 },
  summary: "formula error scan",
});
console.log(errorScan.ndjson);

const dashboardInspect = await workbook.inspect({
  kind: "table",
  range: "Dashboard!A1:L23",
  include: "values,formulas",
  tableMaxRows: 24,
  tableMaxCols: 12,
  maxChars: 4000,
});
console.log(dashboardInspect.ndjson);

for (const sheetName of ["Dashboard", "Sales_Data", "Analysis"]) {
  const preview = await workbook.render({ sheetName, autoCrop: "all", scale: 1, format: "png" });
  await fs.writeFile(
    path.join(outputDir, `${sheetName.toLowerCase()}_preview.png`),
    new Uint8Array(await preview.arrayBuffer()),
  );
}

const xlsx = await SpreadsheetFile.exportXlsx(workbook);
await xlsx.save(path.join(outputDir, "sales_revenue_analysis_dashboard.xlsx"));
