import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const workbookPath = process.argv[2];
if (!workbookPath) {
  throw new Error("Usage: node read_workbook_for_article.mjs <workbook.xlsx>");
}

const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(workbookPath));
let targets = [
  ["1 Source Inventory", "A1:J36"],
  ["3 Parker 3Y Trend", "A1:G23"],
  ["4 Parker Segments", "A1:J32"],
  ["5 Peer Comparison", "A1:Q28"],
  ["6 End Markets", "A1:L28"],
  ["7 GAAP vs Adjusted", "A1:I35"],
  ["8 Guidance Accuracy", "A1:N35"],
  ["9 Mgmt vs External", "A1:G22"],
  ["10 Chart Specs", "A1:J18"],
  ["11 Article Outline", "A1:E20"],
  ["Checks", "A1:G35"],
];

if (process.argv[3]) {
  targets = targets.filter(([sheetName]) => sheetName === process.argv[3]);
}

const output = {};
for (const [sheetName, range] of targets) {
  const result = await workbook.inspect({
    kind: "table",
    range: `${sheetName}!${range}`,
    include: "values,formulas",
    tableMaxRows: 40,
    tableMaxCols: 16,
    tableMaxCellChars: 500,
    maxChars: 30000,
  });
  output[sheetName] = result.ndjson;
}

console.log(JSON.stringify(output, null, 2));
