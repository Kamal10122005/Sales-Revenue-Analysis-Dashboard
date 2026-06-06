import path from "node:path";
import { fileURLToPath } from "node:url";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const input = await FileBlob.load(path.join(__dirname, "..", "outputs", "sales_revenue_analysis_dashboard.xlsx"));
const workbook = await SpreadsheetFile.importXlsx(input);

const sheets = await workbook.inspect({
  kind: "sheet",
  include: "id,name",
  maxChars: 2000,
});
console.log(sheets.ndjson);

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 100 },
  summary: "saved workbook formula error scan",
});
console.log(errors.ndjson);

const kpis = await workbook.inspect({
  kind: "table",
  range: "Dashboard!A5:L7",
  include: "values,formulas",
  tableMaxRows: 3,
  tableMaxCols: 12,
  maxChars: 2500,
});
console.log(kpis.ndjson);
