import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const workbookPath = process.argv[2];
const renderDir = process.argv[3];
if (!workbookPath) {
  throw new Error("Usage: node validate_workbook.mjs <workbook.xlsx> [render-directory]");
}

const absolutePath = path.resolve(workbookPath);
const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(absolutePath));
const summary = await workbook.inspect({
  kind: "workbook,sheet",
  include: "id,name",
  maxChars: 20000,
});
const summaryText = summary.ndjson ?? String(summary);
const formulaScan = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#NUM!|#NULL!",
  options: { useRegex: true, maxResults: 500 },
  maxChars: 20000,
});
const formulaText = formulaScan.ndjson ?? String(formulaScan);
const formulaErrorsFound = !formulaText.includes("matched 0 entries");

const sheets = summaryText
  .split("\n")
  .map((line) => {
    try { return JSON.parse(line); } catch { return null; }
  })
  .filter((entry) => entry?.kind === "sheet")
  .map((entry) => entry.name);

if (renderDir) {
  const absoluteRenderDir = path.resolve(renderDir);
  await fs.mkdir(absoluteRenderDir, { recursive: true });
  for (const sheetName of sheets) {
    const preview = await workbook.render({
      sheetName,
      autoCrop: "all",
      scale: 0.7,
      format: "png",
    });
    const safeName = sheetName.replace(/[^A-Za-z0-9]+/g, "_").replace(/^_|_$/g, "");
    await fs.writeFile(
      path.join(absoluteRenderDir, `${safeName}.png`),
      new Uint8Array(await preview.arrayBuffer()),
    );
  }
}

console.log(JSON.stringify({
  workbook: absolutePath,
  sheets,
  formulaErrorsFound,
  renderedTo: renderDir ? path.resolve(renderDir) : null,
  status: formulaErrorsFound ? "FAIL" : "PASS",
}, null, 2));
if (formulaErrorsFound) {
  console.error(formulaText);
  process.exitCode = 1;
}
