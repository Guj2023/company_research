import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = path.resolve(
  process.argv[2] ?? path.join(process.cwd(), "outputs", "parker-example"),
);
const previewDir = path.join(outputDir, "previews");
const outputPath = path.join(
  outputDir,
  "Parker_Industrial_Financial_Analysis_Framework.xlsx",
);

await fs.mkdir(previewDir, { recursive: true });

const palette = {
  navy: "#17365D",
  blue: "#2F75B5",
  teal: "#1F4E78",
  lightBlue: "#D9EAF7",
  paleBlue: "#EAF3F8",
  gold: "#E2B93B",
  paleGold: "#FFF2CC",
  green: "#548235",
  paleGreen: "#E2F0D9",
  red: "#C00000",
  paleRed: "#FCE4D6",
  gray: "#666666",
  lightGray: "#F2F2F2",
  border: "#D9E1F2",
  white: "#FFFFFF",
  black: "#000000",
};

const workbook = Workbook.create();
const sheetNames = [
  "Cover",
  "1 Source Inventory",
  "2 Master Dataset",
  "3 Parker 3Y Trend",
  "4 Parker Segments",
  "4b Growth Evidence",
  "5 Peer Comparison",
  "6 End Markets",
  "7 GAAP vs Adjusted",
  "8 Guidance Accuracy",
  "9 Mgmt vs External",
  "10 Chart Specs",
  "11 Article Outline",
  "Checks",
];
const sheets = {};
for (const name of sheetNames) sheets[name] = workbook.worksheets.add(name);

function columnLetter(columnNumber) {
  let n = columnNumber;
  let result = "";
  while (n > 0) {
    n -= 1;
    result = String.fromCharCode(65 + (n % 26)) + result;
    n = Math.floor(n / 26);
  }
  return result;
}

function styleBase(sheet) {
  sheet.showGridLines = false;
  const used = sheet.getUsedRange();
  if (used) {
    used.format.font = { name: "Aptos", size: 10, color: palette.black };
    used.format.verticalAlignment = "top";
  }
}

function writeTitle(sheet, title, subtitle, lastColumn) {
  sheet.getRange(`A1:${lastColumn}1`).merge();
  sheet.getRange("A1").values = [[title]];
  sheet.getRange(`A1:${lastColumn}1`).format = {
    fill: palette.navy,
    font: { name: "Aptos Display", size: 20, bold: true, color: palette.white },
    verticalAlignment: "center",
  };
  sheet.getRange(`A1:${lastColumn}1`).format.rowHeight = 34;
  sheet.getRange(`A2:${lastColumn}2`).merge();
  sheet.getRange("A2").values = [[subtitle]];
  sheet.getRange(`A2:${lastColumn}2`).format = {
    fill: palette.paleBlue,
    font: { name: "Aptos", size: 10, color: palette.teal, italic: true },
    wrapText: true,
    verticalAlignment: "center",
  };
  sheet.getRange(`A2:${lastColumn}2`).format.rowHeight = 34;
}

function writeHeader(sheet, row, headers) {
  const last = columnLetter(headers.length);
  const range = sheet.getRange(`A${row}:${last}${row}`);
  range.values = [headers];
  range.format = {
    fill: palette.teal,
    font: { name: "Aptos", size: 10, bold: true, color: palette.white },
    wrapText: true,
    verticalAlignment: "center",
    borders: { preset: "all", style: "thin", color: palette.border },
  };
  range.format.rowHeight = 30;
}

function writeRows(sheet, startRow, rows) {
  if (!rows.length) return startRow - 1;
  const last = columnLetter(rows[0].length);
  const endRow = startRow + rows.length - 1;
  const range = sheet.getRange(`A${startRow}:${last}${endRow}`);
  range.values = rows;
  range.format = {
    font: { name: "Aptos", size: 10, color: palette.black },
    verticalAlignment: "top",
    borders: { preset: "all", style: "thin", color: palette.border },
  };
  for (let r = startRow; r <= endRow; r += 1) {
    if ((r - startRow) % 2 === 1) {
      sheet.getRange(`A${r}:${last}${r}`).format.fill = "#F8FBFD";
    }
  }
  return endRow;
}

function setWidths(sheet, widths) {
  widths.forEach((width, index) => {
    const col = columnLetter(index + 1);
    sheet.getRange(`${col}:${col}`).format.columnWidth = width;
  });
}

function wrapColumns(sheet, columns, startRow, endRow) {
  for (const col of columns) {
    sheet.getRange(`${col}${startRow}:${col}${endRow}`).format.wrapText = true;
  }
}

function writeSection(sheet, row, text, lastColumn) {
  sheet.getRange(`A${row}:${lastColumn}${row}`).merge();
  sheet.getRange(`A${row}`).values = [[text]];
  sheet.getRange(`A${row}:${lastColumn}${row}`).format = {
    fill: palette.lightBlue,
    font: { name: "Aptos", size: 11, bold: true, color: palette.navy },
    borders: { preset: "outside", style: "thin", color: palette.border },
  };
  sheet.getRange(`A${row}:${lastColumn}${row}`).format.rowHeight = 24;
}

const sourceInventory = [
  [
    "PH26_PRES",
    "Parker-Hannifin",
    "FY26 Q4 Earnings Presentation",
    "Earnings Presentation",
    "FY2026 Q4 and full year ended 2026-06-30; FY2027 guidance",
    "2026-08-06",
    "Parker-Hannifin",
    "Company-issued",
    "resources/Parker_FY2026_Q4_Earnings_Presentation.pdf",
    32,
    "https://d1io3yog0oux5.cloudfront.net/_d084402dee948650f18311501e35cacd/parker/db/2288/22100/presentation/Parker+Hannifin+FY26+Q4+Earnings+Presentation.pdf",
    "Available",
    "Best source for FY2027 guidance, market-vertical exposure/outlook, cash-flow reconciliation, and visual management commentary.",
  ],
  [
    "PH26_ER",
    "Parker-Hannifin",
    "Parker Reports Record Fiscal 2026 Fourth Quarter and Full Year Results",
    "Earnings Release",
    "FY2026 Q4 and full year ended 2026-06-30",
    "2026-08-06",
    "Parker-Hannifin",
    "Company-issued",
    "resources/Parker_FY2026_Earnings_Release.pdf",
    10,
    "https://d1io3yog0oux5.cloudfront.net/_d084402dee948650f18311501e35cacd/parker/news/2026-08-06_Parker_Reports_Record_Fiscal_2026_Fourth_Quarter_509.pdf",
    "Available",
    "Primary audited-style source for FY2026 income statement, segments, organic growth, cash flow, and GAAP/non-GAAP reconciliations.",
  ],
  [
    "PH26_CALL",
    "Parker-Hannifin",
    "Parker-Hannifin (PH) Q4 2026 Earnings Call Transcript",
    "Earnings Call Transcript",
    "FY2026 Q4 call held 2026-08-06",
    "2026-08-13",
    "The Motley Fool transcript republished by Yahoo Finance",
    "Third-party transcript of company call",
    "resources/Parker_FY2026_Q4_Earnings_Call_Transcript.html",
    "N/A (HTML)",
    "https://finance.yahoo.com/markets/stocks/articles/parker-hannifin-ph-q4-2026-124544600.html",
    "Available",
    "Best source for qualitative management explanations, analyst questions, pricing/volume, capacity, and end-market detail. HTML has no canonical pages.",
  ],
  [
    "PH25_ER",
    "Parker-Hannifin",
    "Parker Reports Fiscal 2025 Fourth Quarter and Full Year Results",
    "Earnings Release",
    "FY2025 Q4 and full year ended 2025-06-30; initial FY2026 guidance",
    "2025-08-07",
    "Parker-Hannifin",
    "Company-issued",
    "resources/parker_historical/Parker_FY2025_Q4_Full_Year_Earnings_Release.pdf",
    9,
    "https://d1io3yog0oux5.cloudfront.net/_d084402dee948650f18311501e35cacd/parker/news/2025-08-07_Parker_Reports_Fiscal_2025_Fourth_Quarter_and_487.pdf",
    "Available",
    "Primary source for FY2025 facts and initial FY2026 guidance.",
  ],
  [
    "PH24_ER",
    "Parker-Hannifin",
    "Parker Reports Fiscal 2024 Fourth Quarter and Full Year Results and Issues Guidance for Fiscal 2025",
    "Earnings Release",
    "FY2024 Q4 and full year ended 2024-06-30; initial FY2025 guidance",
    "2024-08-08",
    "Parker-Hannifin",
    "Company-issued",
    "resources/parker_historical/Parker_FY2024_Q4_Full_Year_Earnings_Release.pdf",
    12,
    "https://d1io3yog0oux5.cloudfront.net/_d084402dee948650f18311501e35cacd/parker/news/2024-08-08_Parker_Reports_Fiscal_2024_Fourth_Quarter_and_463.pdf",
    "Available",
    "Primary source for FY2024 facts and initial FY2025 guidance; dollar tables are in thousands and are normalized to USD millions in the dataset.",
  ],
  [
    "PH26_10K_GAP",
    "Parker-Hannifin",
    "FY2026 Form 10-K",
    "10-K / Annual Report",
    "FY2026 ended 2026-06-30",
    "N/A",
    "Parker-Hannifin / SEC",
    "Company-issued filing",
    "N/A",
    "N/A",
    "https://investors.parker.com/sec-filings/annual-reports",
    "Unavailable as of 2026-08-19",
    "Not filed or supplied at collection date. No prior-year 10-K was substituted; footnote-level diligence remains a gap.",
  ],
  [
    "ETN26Q2_ER",
    "Eaton",
    "Eaton Reports Record Second Quarter 2026 Results",
    "Earnings Release",
    "Calendar Q2 2026 ended 2026-06-30",
    "2026-07-31",
    "Eaton",
    "Company-issued SEC exhibit",
    "resources/competitors_2026/Eaton_Q2_2026_Earnings_Release.html",
    "N/A (HTML)",
    "https://www.sec.gov/Archives/edgar/data/1551182/000155118226000027/etn06302026exhibit99.htm",
    "Available",
    "Current peer signal for electrical infrastructure, data centers, aerospace, organic growth, margins, orders, backlog, and guidance.",
  ],
  [
    "HONA26Q2_ER",
    "Honeywell Aerospace",
    "Honeywell Aerospace reports second quarter results; updates 2026 outlook",
    "Earnings Release",
    "Calendar Q2 2026 ended 2026-06-27",
    "2026-08-05",
    "Honeywell Aerospace",
    "Company-issued SEC exhibit",
    "resources/competitors_2026/Honeywell_Aerospace_Q2_2026_Earnings_Release.html",
    "N/A (HTML)",
    "https://www.sec.gov/Archives/edgar/data/2089271/000208927126000020/exhibit991q22026earningsre.htm",
    "Available",
    "Pure-play aerospace comparator; useful for aftermarket/OE/defense trends, supply constraints, backlog, orders, and revised guidance.",
  ],
  [
    "MOG26Q3_ER",
    "Moog",
    "Moog Inc. Achieves Record Third Quarter 2026 Results Through Operational Excellence and Raises Full-Year Guidance",
    "Earnings Release",
    "Fiscal Q3 2026 ended 2026-06-27",
    "2026-07-31",
    "Moog",
    "Company-issued",
    "resources/competitors_2026/Moog_FY2026_Q3_Earnings_Release.pdf",
    11,
    "https://www.moog.com/content/dam/moog/literature/Corporate/Investors/press-releases-pdf/2026/q3/Moog-FY26-Q3-Results.pdf",
    "Available",
    "Motion-control peer with aerospace, defense, industrial, data-center cooling, margin, backlog, and cash-flow data.",
  ],
  [
    "PWC_AD26",
    "Aerospace & Defense industry",
    "Global aerospace and defense: Annual industry performance and outlook, 2026 edition",
    "Investor Research",
    "2025 industry performance and 2026 outlook",
    "2026-06-09",
    "PwC",
    "Third-party",
    "resources/industry_analysis/PwC_Global_Aerospace_Defense_Outlook_2026.pdf",
    50,
    "https://www.pwc.com/us/en/industries/industrial-products/library/assets/pwc-aerospace-and-defense-annual-performance-2026.pdf",
    "Available",
    "Industry benchmark for commercial aerospace, defense, backlog, capacity, supply chains, aftermarket, and margins; includes Parker Aerospace peer tables.",
  ],
  [
    "MCK_AW26",
    "Commercial aerospace industry",
    "Is Commercial Aerospace Ready for a Demand Reckoning?",
    "Investor Research",
    "Two-to-three-year commercial aerospace outlook; survey run May 2026",
    "2026-07-13 (PDF metadata)",
    "McKinsey & Company / Aviation Week",
    "Third-party",
    "resources/industry_analysis/McKinsey_AviationWeek_Commercial_Aerospace_Demand_2026.pdf",
    8,
    "https://aviationweek.com/system/files/datasheets/AW_McKinsey_Whitepaper_Final%20Design.pdf",
    "Available",
    "Counterweight to backlog optimism: airline sentiment, slowdown risk, shortages, and the aftermarket retirement cliff.",
  ],
  [
    "DELOITTE_MFG26",
    "Manufacturing industry",
    "2026 Manufacturing Industry Outlook",
    "Investor Research",
    "2026 manufacturing outlook",
    "2025-11-13",
    "Deloitte Research Center for Energy & Industrials",
    "Third-party",
    "resources/industry_analysis/Deloitte_Manufacturing_Industry_Outlook_2026.pdf",
    14,
    "https://www.deloitte.com/content/dam/assets-zone4/br/pt/docs/industries/energy-resources-industrials/2026/2026-Manufacturing-Industry-Outlook.pdf",
    "Available",
    "Industrial direction: automation, smart manufacturing, supply chains, data centers, semiconductors, aftermarket, and talent.",
  ],
  [
    "UOB_2H26",
    "Global markets / industrials",
    "2H 2026 Investment Outlook: Building Resilience in a Changing Landscape",
    "Investor Research",
    "Second half 2026",
    "2026-06-19 (PDF metadata)",
    "UOB Private Bank",
    "Third-party",
    "resources/industry_analysis/UOB_2H_2026_Market_Outlook.pdf",
    37,
    "https://www.uob.com.sg/assets/web-resources/personal/pdf/invest/market-outlook/2h-2026-market-outlook.pdf",
    "Available",
    "Bank/investor perspective on strategic reindustrialization, grid demand, automation, robotics, sensors, and execution bottlenecks.",
  ],
];

const masterRows = [];
function addMetric({
  company,
  fiscal,
  grain,
  category,
  metric,
  segment = "Total Company",
  endMarket = "All",
  value,
  unit,
  basis,
  yoy = "N/A",
  source,
  page,
  notes = "",
}) {
  masterRows.push({
    company,
    fiscal,
    grain,
    category,
    metric,
    segment,
    endMarket,
    value,
    unit,
    basis,
    yoy,
    source,
    page,
    notes,
  });
}

const parkerAnnual = [
  {
    fiscal: "FY2024 ended 2024-06-30",
    source: "PH24_ER",
    sales: 19929.606,
    salesGrowth: 4.5,
    organic: 2.3,
    acquisitions: 2.6,
    currency: -0.1,
    divestitures: -0.3,
    soi: 4287.13,
    margin: 21.5,
    adjSoi: 4953.792,
    adjMargin: 24.9,
    marginBps: 240,
    adjMarginBps: 200,
    netIncome: 2844.215,
    adjNetIncome: 3313.459,
    eps: 21.84,
    adjEps: 25.44,
    ocf: 3384.329,
    ocfMargin: 17.0,
    fcf: 2984.217,
    fcfMargin: "N/A",
    fcfConversion: "N/A",
    capex: 400.112,
    dividends: 782.048,
    repurchases: "N/A",
    acquisitionSpend: 0,
    leverage: "N/A",
    pages: { growth: 4, profit: 7, income: 5, cash: 9, capital: 9 },
    note: "FY2024 source tables report USD thousands; dataset values are normalized to USD millions.",
  },
  {
    fiscal: "FY2025 ended 2025-06-30",
    source: "PH25_ER",
    sales: 19850,
    salesGrowth: -0.4,
    organic: 1.3,
    acquisitions: "N/A",
    currency: -0.2,
    divestitures: -1.5,
    soi: 4561,
    margin: 23.0,
    adjSoi: 5189,
    adjMargin: 26.1,
    marginBps: 150,
    adjMarginBps: 120,
    netIncome: 3531,
    adjNetIncome: 3559,
    eps: 27.12,
    adjEps: 27.33,
    ocf: 3776,
    ocfMargin: 19.0,
    fcf: 3341,
    fcfMargin: 16.8,
    fcfConversion: 95,
    capex: 435,
    dividends: 861,
    repurchases: 1600,
    acquisitionSpend: "N/A",
    leverage: 1.7,
    pages: { growth: 5, profit: 5, income: 6, cash: 8, capital: 8 },
    note: "Acquisition contribution and acquisition cash spending were not disclosed as separate FY2025 line items in the supplied release.",
  },
  {
    fiscal: "FY2026 ended 2026-06-30",
    source: "PH26_ER",
    sales: 21499,
    salesGrowth: 8.3,
    organic: 6.6,
    acquisitions: 1.2,
    currency: 1.2,
    divestitures: -0.7,
    soi: 5273,
    margin: 24.5,
    adjSoi: 5876,
    adjMargin: 27.3,
    marginBps: 150,
    adjMarginBps: 120,
    netIncome: 3648,
    adjNetIncome: 4139,
    eps: 28.48,
    adjEps: 32.31,
    ocf: 4364,
    ocfMargin: 20.3,
    fcf: 3905,
    fcfMargin: 18.2,
    fcfConversion: 107,
    capex: 459,
    dividends: 936,
    repurchases: 1000,
    acquisitionSpend: 1014,
    leverage: 1.4,
    pages: { growth: 6, profit: 6, income: 7, cash: 9, capital: 9 },
    note: "FY2026 free cash flow metrics and leverage are sourced from the earnings presentation where explicitly reconciled.",
  },
];

for (const y of parkerAnnual) {
  const common = {
    company: "Parker-Hannifin",
    fiscal: y.fiscal,
    grain: "Full Year",
    segment: "Total Company",
    endMarket: "All",
  };
  addMetric({ ...common, category: "Growth", metric: "Net sales", value: y.sales, unit: "USD millions", basis: "Reported (GAAP)", yoy: `${y.salesGrowth}%`, source: y.source, page: y.fiscal.includes("2024") ? 4 : y.fiscal.includes("2025") ? 4 : 5, notes: y.note });
  addMetric({ ...common, category: "Growth", metric: "Reported sales growth", value: y.salesGrowth, unit: "%", basis: "Reported", yoy: `${y.salesGrowth}%`, source: y.source, page: y.pages.growth, notes: "Percentage value stored in percent units (8.3 means 8.3%)." });
  addMetric({ ...common, category: "Growth", metric: "Organic sales growth", value: y.organic, unit: "%", basis: "Adjusted (non-GAAP)", yoy: `${y.organic}%`, source: y.source, page: y.pages.growth, notes: "Company-defined organic growth." });
  addMetric({ ...common, category: "Growth", metric: "Acquisition contribution", value: y.acquisitions, unit: "%", basis: "Growth bridge", source: y.source, page: y.pages.growth, notes: y.acquisitions === "N/A" ? "Not separately disclosed; no estimate made." : "Explicit contribution in company growth reconciliation." });
  addMetric({ ...common, category: "Growth", metric: "Currency / FX contribution", value: y.currency, unit: "%", basis: "Growth bridge", source: y.source, page: y.pages.growth, notes: "Sign follows the company reconciliation." });
  addMetric({ ...common, category: "Growth", metric: "Divestiture contribution", value: y.divestitures, unit: "%", basis: "Growth bridge", source: y.source, page: y.pages.growth, notes: "Sign follows the company reconciliation." });
  addMetric({ ...common, category: "Growth", metric: "Price contribution", value: "N/A", unit: "%", basis: "Not disclosed", source: y.source, page: y.pages.growth, notes: "No full-year numeric price contribution disclosed in the supplied materials." });
  addMetric({ ...common, category: "Growth", metric: "Volume contribution", value: "N/A", unit: "%", basis: "Not disclosed", source: y.source, page: y.pages.growth, notes: "No full-year numeric volume contribution disclosed in the supplied materials." });
  addMetric({ ...common, category: "Profitability", metric: "Segment operating income", value: y.soi, unit: "USD millions", basis: "Reported", yoy: "N/A", source: y.source, page: y.pages.profit, notes: y.note });
  addMetric({ ...common, category: "Profitability", metric: "Adjusted segment operating income", value: y.adjSoi, unit: "USD millions", basis: "Adjusted (non-GAAP)", source: y.source, page: y.pages.profit, notes: y.note });
  addMetric({ ...common, category: "Profitability", metric: "Segment operating margin", value: y.margin, unit: "%", basis: "Reported", yoy: `${y.marginBps} bps`, source: y.source, page: y.pages.profit, notes: "Company-reported total segment operating margin." });
  addMetric({ ...common, category: "Profitability", metric: "Adjusted segment operating margin", value: y.adjMargin, unit: "%", basis: "Adjusted (non-GAAP)", yoy: `${y.adjMarginBps} bps`, source: y.source, page: y.pages.profit, notes: "Company-reported total adjusted segment operating margin." });
  addMetric({ ...common, category: "Profitability", metric: "Reported margin expansion", value: y.marginBps, unit: "basis points", basis: "Reported", source: y.source, page: 1, notes: "Year-over-year change disclosed by company." });
  addMetric({ ...common, category: "Profitability", metric: "Adjusted margin expansion", value: y.adjMarginBps, unit: "basis points", basis: "Adjusted (non-GAAP)", source: y.source, page: 1, notes: "Year-over-year change disclosed by company." });
  addMetric({ ...common, category: "Profitability", metric: "Net income attributable to common shareholders", value: y.netIncome, unit: "USD millions", basis: "Reported (GAAP)", source: y.source, page: y.pages.income, notes: y.note });
  addMetric({ ...common, category: "Profitability", metric: "Adjusted net income", value: y.adjNetIncome, unit: "USD millions", basis: "Adjusted (non-GAAP)", source: y.source, page: y.pages.income, notes: y.note });
  addMetric({ ...common, category: "Profitability", metric: "Diluted EPS", value: y.eps, unit: "USD/share", basis: "Reported (GAAP)", source: y.source, page: y.pages.income, notes: "Diluted earnings per share attributable to common shareholders." });
  addMetric({ ...common, category: "Profitability", metric: "Adjusted diluted EPS", value: y.adjEps, unit: "USD/share", basis: "Adjusted (non-GAAP)", source: y.source, page: y.pages.income, notes: "Company-reconciled adjusted diluted EPS." });
  addMetric({ ...common, category: "Cash Flow", metric: "Operating cash flow", value: y.ocf, unit: "USD millions", basis: "Reported (GAAP)", source: y.source, page: y.pages.cash, notes: y.note });
  addMetric({ ...common, category: "Cash Flow", metric: "Operating cash flow margin", value: y.ocfMargin, unit: "%", basis: "Reported / disclosed ratio", source: y.fiscal.includes("2025") || y.fiscal.includes("2026") ? "PH26_PRES" : y.source, page: y.fiscal.includes("2025") || y.fiscal.includes("2026") ? 29 : 1, notes: "Company-disclosed ratio." });
  addMetric({ ...common, category: "Cash Flow", metric: "Free cash flow", value: y.fcf, unit: "USD millions", basis: "Adjusted (non-GAAP)", source: y.fiscal.includes("2025") || y.fiscal.includes("2026") ? "PH26_PRES" : y.source, page: y.fiscal.includes("2025") || y.fiscal.includes("2026") ? 29 : 9, notes: "Free cash flow = operating cash flow less capital expenditures." });
  addMetric({ ...common, category: "Cash Flow", metric: "Free cash flow margin", value: y.fcfMargin, unit: "%", basis: y.fcfMargin === "N/A" ? "Not disclosed" : "Adjusted (non-GAAP)", source: y.fiscal.includes("2024") ? y.source : "PH26_PRES", page: y.fiscal.includes("2024") ? 9 : 29, notes: y.fcfMargin === "N/A" ? "Not disclosed; no estimate made." : "Company-disclosed ratio." });
  addMetric({ ...common, category: "Cash Flow", metric: "Free cash flow conversion", value: y.fcfConversion, unit: "%", basis: y.fcfConversion === "N/A" ? "Not disclosed" : "Adjusted (non-GAAP)", source: y.fiscal.includes("2024") ? y.source : "PH26_PRES", page: y.fiscal.includes("2024") ? 9 : 29, notes: y.fcfConversion === "N/A" ? "Not disclosed; no estimate made." : "Free cash flow divided by net income, as defined by Parker." });
  addMetric({ ...common, category: "Capital Allocation", metric: "Capital expenditures", value: y.capex, unit: "USD millions", basis: "Reported (GAAP cash flow)", source: y.source, page: y.pages.capital, notes: y.note });
  addMetric({ ...common, category: "Capital Allocation", metric: "Dividends paid", value: y.dividends, unit: "USD millions", basis: "Reported (GAAP cash flow)", source: y.source, page: y.pages.capital, notes: y.note });
  addMetric({ ...common, category: "Capital Allocation", metric: "Share repurchases", value: y.repurchases, unit: "USD millions", basis: y.repurchases === "N/A" ? "Not disclosed" : "Company-disclosed rounded amount", source: y.fiscal.includes("2026") ? "PH26_PRES" : y.source, page: y.fiscal.includes("2026") ? 11 : 1, notes: y.repurchases === "N/A" ? "Exact share repurchases were not separately disclosed; net common stock activity is shown in the cash-flow statement." : "Rounded amount disclosed by management." });
  addMetric({ ...common, category: "Capital Allocation", metric: "Acquisition cash spending", value: y.acquisitionSpend, unit: "USD millions", basis: y.acquisitionSpend === "N/A" ? "Not disclosed" : "Reported (GAAP cash flow)", source: y.source, page: y.pages.capital, notes: y.acquisitionSpend === "N/A" ? "No separate acquisitions line in the supplied FY2025 cash-flow statement; no estimate made." : y.note });
  addMetric({ ...common, category: "Leverage", metric: "Net debt / adjusted EBITDA TTM", value: y.leverage, unit: "x", basis: y.leverage === "N/A" ? "Not disclosed" : "Adjusted (non-GAAP)", source: y.leverage === "N/A" ? y.source : "PH26_PRES", page: y.leverage === "N/A" ? y.pages.capital : 11, notes: y.leverage === "N/A" ? "Not prominently disclosed in the supplied FY2024 materials." : "Company-disclosed leverage ratio." });
}

addMetric({ company: "Parker-Hannifin", fiscal: "FY2026 ended 2026-06-30", grain: "Full Year", category: "Capital Allocation", metric: "Curtis Instruments acquisition", value: 1000, unit: "USD millions (rounded)", basis: "Company-disclosed transaction", source: "PH26_PRES", page: 11, notes: "Completed acquisition; rounded capital-deployment amount." });
addMetric({ company: "Parker-Hannifin", fiscal: "FY2026 ended 2026-06-30", grain: "Full Year", category: "Capital Allocation", metric: "Announced Filtration Group and CIRCOR Aerospace acquisitions", value: 11800, unit: "USD millions (combined, rounded)", basis: "Company-disclosed announced value", source: "PH26_PRES", page: 11, notes: "Pending transactions excluded from FY2027 guidance." });
addMetric({ company: "Parker-Hannifin", fiscal: "FY2026 Q4 ended 2026-06-30", grain: "Quarter (Q4)", category: "Orders / Backlog", metric: "Rolling 12-month order rate", value: 12, unit: "%", basis: "Constant currency; excludes divestitures", source: "PH26_ER", page: 3, notes: "All-business rolling 12-month comparison." });
addMetric({ company: "Parker-Hannifin", fiscal: "FY2026 Q4 ended 2026-06-30", grain: "Quarter (Q4)", category: "Orders / Backlog", metric: "Backlog", value: 12800, unit: "USD millions", basis: "Reported", yoy: "16%", source: "PH26_CALL", page: "N/A (HTML)", notes: "Record backlog; management stated 16% growth versus prior year." });
addMetric({ company: "Parker-Hannifin", fiscal: "FY2026 Q4 ended 2026-06-30", grain: "Quarter (Q4)", category: "Orders / Backlog", metric: "Aerospace backlog", segment: "Aerospace Systems", value: 8500, unit: "USD millions", basis: "Reported", yoy: "15%", source: "PH26_CALL", page: "N/A (HTML)", notes: "Record aerospace backlog." });

const segmentData = [
  ["FY2024 ended 2024-06-30", "North America Businesses", 8800.036, -2.2, 22.3, 24.6, 150, 170, "PH24_ER", 11, 12, "Q4 exit commentary: softness continued in transportation and off-highway markets."],
  ["FY2024 ended 2024-06-30", "International Businesses", 5657.11, -2.0, 21.4, 23.6, 40, 70, "PH24_ER", 11, 12, "Q4 exit commentary: Europe remained soft; Asia sales declined at a decreasing rate."],
  ["FY2024 ended 2024-06-30", "Aerospace Systems", 5472.46, 17.2, 20.3, 26.6, 740, 380, "PH24_ER", 7, 7, "Broad commercial and defense strength; aftermarket supported adjusted margin."],
  ["FY2025 ended 2025-06-30", "North America Businesses", 8134, -3.7, 23.2, 25.5, 90, 90, "PH25_ER", 5, 5, "Q4 exit commentary: gradual broad-based improvement and positive order rates."],
  ["FY2025 ended 2025-06-30", "International Businesses", 5531, -1.9, 22.2, 24.5, 80, 90, "PH25_ER", 5, 5, "Q4 organic growth turned positive, led by APAC."],
  ["FY2025 ended 2025-06-30", "Aerospace Systems", 6185, 12.6, 23.3, 28.5, 300, 190, "PH25_ER", 5, 5, "Aftermarket strength and record backlog supported growth and margin."],
  ["FY2026 ended 2026-06-30", "North America Businesses", 8392, 3.1, 24.3, 26.3, 110, 80, "PH26_ER", 6, 6, "Q4 exit commentary: industrial recovery broadened and sales improved across all verticals."],
  ["FY2026 ended 2026-06-30", "International Businesses", 6046, 3.9, 23.1, 25.8, 90, 130, "PH26_ER", 6, 6, "APAC led growth; full-year regional organic rates were 10.2% APAC, 0.1% EMEA, and -3.3% Latin America."],
  ["FY2026 ended 2026-06-30", "Aerospace Systems", 7061, 13.4, 26.0, 29.9, 270, 140, "PH26_ER", 6, 6, "Fourth consecutive fiscal year of double-digit organic growth; record backlog."],
];

for (const [fiscal, segment, sales, organic, margin, adjMargin, marginBps, adjMarginBps, source, salesPage, marginPage, commentary] of segmentData) {
  addMetric({ company: "Parker-Hannifin", fiscal, grain: "Full Year", category: "Segment", metric: "Segment sales", segment, value: sales, unit: "USD millions", basis: "Reported", source, page: salesPage, notes: fiscal.includes("2024") ? "Normalized from USD thousands to USD millions." : "" });
  addMetric({ company: "Parker-Hannifin", fiscal, grain: "Full Year", category: "Segment", metric: "Segment organic sales growth", segment, value: organic, unit: "%", basis: "Adjusted (non-GAAP)", source, page: salesPage, notes: "Company-defined organic growth." });
  addMetric({ company: "Parker-Hannifin", fiscal, grain: "Full Year", category: "Segment", metric: "Segment operating margin", segment, value: margin, unit: "%", basis: "Reported", source, page: marginPage, notes: commentary });
  addMetric({ company: "Parker-Hannifin", fiscal, grain: "Full Year", category: "Segment", metric: "Adjusted segment operating margin", segment, value: adjMargin, unit: "%", basis: "Adjusted (non-GAAP)", source, page: marginPage, notes: commentary });
  addMetric({ company: "Parker-Hannifin", fiscal, grain: "Full Year", category: "Segment", metric: "Reported segment margin change", segment, value: marginBps, unit: "basis points", basis: "Derived from disclosed current/prior-year margins", source, page: marginPage, notes: "Transparent arithmetic difference; not a separate management estimate." });
  addMetric({ company: "Parker-Hannifin", fiscal, grain: "Full Year", category: "Segment", metric: "Adjusted segment margin change", segment, value: adjMarginBps, unit: "basis points", basis: "Derived from disclosed current/prior-year margins", source, page: marginPage, notes: "Transparent arithmetic difference; not a separate management estimate." });
}

const regionalData = [
  ["FY2025 ended 2025-06-30", "EMEA", -5.3, 1.3, "N/A", -6.6, "PH25_ER", 5],
  ["FY2025 ended 2025-06-30", "Asia Pacific", 2.3, -1.1, "N/A", 3.4, "PH25_ER", 5],
  ["FY2025 ended 2025-06-30", "Latin America", -2.2, -11.5, "N/A", 9.3, "PH25_ER", 5],
  ["FY2026 ended 2026-06-30", "EMEA", 7.0, 5.4, 1.5, 0.1, "PH26_ER", 6],
  ["FY2026 ended 2026-06-30", "Asia Pacific", 13.6, 0.4, 3.0, 10.2, "PH26_ER", 6],
  ["FY2026 ended 2026-06-30", "Latin America", 0.7, 4.0, 0.0, -3.3, "PH26_ER", 6],
];
for (const [fiscal, region, reported, currency, acquisitions, organic, source, page] of regionalData) {
  const base = { company: "Parker-Hannifin", fiscal, grain: "Full Year", category: "Regional growth", segment: "International Businesses", endMarket: region, source, page };
  addMetric({ ...base, metric: "Regional reported sales growth", value: reported, unit: "%", basis: "Reported", notes: "No country-level growth was disclosed in the supplied release." });
  addMetric({ ...base, metric: "Regional currency / FX contribution", value: currency, unit: "%", basis: "Growth bridge", notes: "No country-level growth was disclosed in the supplied release." });
  addMetric({ ...base, metric: "Regional acquisition contribution", value: acquisitions, unit: "%", basis: acquisitions === "N/A" ? "Not separately disclosed" : "Growth bridge", notes: acquisitions === "N/A" ? "Acquisition contribution not separately disclosed for FY2025; no estimate made." : "No country-level growth was disclosed." });
  addMetric({ ...base, metric: "Regional organic sales growth", value: organic, unit: "%", basis: "Adjusted (non-GAAP)", notes: "No country-level growth was disclosed in the supplied release." });
}

const adjustmentData = [
  ["FY2024 ended 2024-06-30", "Acquired intangible asset amortization", 577.995, 4.43, "Recurring accounting adjustment", "PH24_ER", 5],
  ["FY2024 ended 2024-06-30", "Business realignment charges", 53.456, 0.40, "Restructuring", "PH24_ER", 5],
  ["FY2024 ended 2024-06-30", "Integration costs to achieve", 38.273, 0.30, "Acquisition-related", "PH24_ER", 5],
  ["FY2024 ended 2024-06-30", "Net gain on divestitures", -25.651, -0.20, "One-time gain", "PH24_ER", 5],
  ["FY2024 ended 2024-06-30", "Tax effect of adjustments", -147.761, -1.12, "Other", "PH24_ER", 5],
  ["FY2024 ended 2024-06-30", "Discrete tax benefit", -27.068, -0.21, "One-time gain", "PH24_ER", 5],
  ["FY2025 ended 2025-06-30", "Acquired intangible asset amortization", 553, 4.25, "Recurring accounting adjustment", "PH25_ER", 6],
  ["FY2025 ended 2025-06-30", "Business realignment charges", 56, 0.43, "Restructuring", "PH25_ER", 6],
  ["FY2025 ended 2025-06-30", "Integration costs to achieve", 22, 0.17, "Acquisition-related", "PH25_ER", 6],
  ["FY2025 ended 2025-06-30", "Gain on sale of buildings", -24, -0.18, "One-time gain", "PH25_ER", 6],
  ["FY2025 ended 2025-06-30", "Gain on divestitures", -252, -1.94, "One-time gain", "PH25_ER", 6],
  ["FY2025 ended 2025-06-30", "Saegertown incident", 8, 0.06, "One-time operating item", "PH25_ER", 6],
  ["FY2025 ended 2025-06-30", "Tax effect of adjustments", -120, -0.93, "Other", "PH25_ER", 6],
  ["FY2025 ended 2025-06-30", "Discrete tax benefits", -215, -1.65, "One-time gain", "PH25_ER", 6],
  ["FY2026 ended 2026-06-30", "Amortization of acquired intangibles", 584, 4.56, "Recurring accounting adjustment", "PH26_ER", 7],
  ["FY2026 ended 2026-06-30", "Business realignment charges", 72, 0.56, "Restructuring", "PH26_ER", 7],
  ["FY2026 ended 2026-06-30", "Integration costs to achieve", 20, 0.15, "Acquisition-related", "PH26_ER", 7],
  ["FY2026 ended 2026-06-30", "Acquisition-related expenses", 41, 0.31, "Acquisition-related", "PH26_ER", 7],
  ["FY2026 ended 2026-06-30", "Insurance-related recoveries", -23, -0.18, "One-time gain", "PH26_ER", 7],
  ["FY2026 ended 2026-06-30", "Tariff refunds", -84, -0.65, "One-time gain", "PH26_ER", 7],
  ["FY2026 ended 2026-06-30", "Other adjustments", 28, 0.21, "One-time operating item", "PH26_ER", 7],
  ["FY2026 ended 2026-06-30", "Tax effect of adjustments", -147, -1.13, "Other", "PH26_ER", 7],
];
for (const [fiscal, metric, amount, epsImpact, classification, source, page] of adjustmentData) {
  addMetric({ company: "Parker-Hannifin", fiscal, grain: "Full Year", category: "GAAP adjustment", metric, value: amount, unit: "USD millions", basis: "Adjustment to reported net income", source, page, notes: `Classification: ${classification}. Amount shown before the separate tax-effect line where applicable.` });
  addMetric({ company: "Parker-Hannifin", fiscal, grain: "Full Year", category: "GAAP adjustment", metric: `${metric} - EPS impact`, value: epsImpact, unit: "USD/share", basis: "Adjustment to reported diluted EPS", source, page, notes: `Classification: ${classification}.` });
}

function addGuidanceRange({ fiscal, metric, low, high, unit, basis, source, page, notes = "" }) {
  const grain = "Forward Full Year";
  addMetric({ company: "Parker-Hannifin", fiscal, grain, category: "Guidance", metric: `${metric} guidance - low`, value: low, unit, basis, source, page, notes });
  addMetric({ company: "Parker-Hannifin", fiscal, grain, category: "Guidance", metric: `${metric} guidance - midpoint`, value: typeof low === "number" && typeof high === "number" ? (low + high) / 2 : "N/A", unit, basis: "Derived midpoint from company range", source, page, notes: `${notes} Midpoint is transparent arithmetic.`.trim() });
  addMetric({ company: "Parker-Hannifin", fiscal, grain, category: "Guidance", metric: `${metric} guidance - high`, value: high, unit, basis, source, page, notes });
}

function addGuidancePoint({ fiscal, metric, midpoint, unit, basis, source, page, notes = "" }) {
  const grain = "Forward Full Year";
  const pointNote = `${notes} Parker disclosed an approximate midpoint, not a low-to-high organic-growth range.`.trim();
  addMetric({ company: "Parker-Hannifin", fiscal, grain, category: "Guidance", metric: `${metric} guidance - low`, value: "N/A", unit, basis: "Not disclosed", source, page, notes: pointNote });
  addMetric({ company: "Parker-Hannifin", fiscal, grain, category: "Guidance", metric: `${metric} guidance - midpoint`, value: midpoint, unit, basis, source, page, notes: pointNote });
  addMetric({ company: "Parker-Hannifin", fiscal, grain, category: "Guidance", metric: `${metric} guidance - high`, value: "N/A", unit, basis: "Not disclosed", source, page, notes: pointNote });
}

const fy25Guide = { fiscal: "FY2025 initial guidance issued 2024-08-08", source: "PH24_ER" };
addGuidanceRange({ ...fy25Guide, metric: "Reported sales growth", low: 1.5, high: 4.5, unit: "%", basis: "Reported guidance", page: 1 });
addGuidanceRange({ ...fy25Guide, metric: "Organic sales growth", low: 2.0, high: 5.0, unit: "%", basis: "Adjusted (non-GAAP) guidance", page: 1 });
addGuidanceRange({ ...fy25Guide, metric: "Segment operating margin", low: 22.1, high: 22.5, unit: "%", basis: "Reported guidance", page: 10 });
addGuidanceRange({ ...fy25Guide, metric: "Adjusted segment operating margin", low: 25.2, high: 25.6, unit: "%", basis: "Adjusted (non-GAAP) guidance", page: 10 });
addGuidanceRange({ ...fy25Guide, metric: "Diluted EPS", low: 22.65, high: 23.35, unit: "USD/share", basis: "Reported guidance", page: 10 });
addGuidanceRange({ ...fy25Guide, metric: "Adjusted diluted EPS", low: 26.30, high: 27.00, unit: "USD/share", basis: "Adjusted (non-GAAP) guidance", page: 10 });
addMetric({ company: "Parker-Hannifin", fiscal: fy25Guide.fiscal, grain: "Forward Full Year", category: "Guidance", metric: "Free cash flow guidance", value: "N/A", unit: "USD millions", basis: "Not disclosed", source: "PH24_ER", page: 1, notes: "No initial FY2025 free-cash-flow range in the supplied release." });

const fy26Guide = { fiscal: "FY2026 initial guidance issued 2025-08-07", source: "PH25_ER" };
addGuidanceRange({ ...fy26Guide, metric: "Reported sales growth", low: 2.0, high: 5.0, unit: "%", basis: "Reported guidance", page: 1 });
addGuidancePoint({ ...fy26Guide, metric: "Organic sales growth", midpoint: 3.0, unit: "%", basis: "Company-disclosed approximate midpoint", page: 1 });
addGuidanceRange({ ...fy26Guide, metric: "Segment operating margin", low: 23.3, high: 23.7, unit: "%", basis: "Reported guidance", page: 9 });
addGuidanceRange({ ...fy26Guide, metric: "Adjusted segment operating margin", low: 26.3, high: 26.7, unit: "%", basis: "Adjusted (non-GAAP) guidance", page: 9 });
addGuidanceRange({ ...fy26Guide, metric: "Diluted EPS", low: 24.68, high: 25.68, unit: "USD/share", basis: "Reported guidance", page: 9 });
addGuidanceRange({ ...fy26Guide, metric: "Adjusted diluted EPS", low: 28.40, high: 29.40, unit: "USD/share", basis: "Adjusted (non-GAAP) guidance", page: 9 });
addMetric({ company: "Parker-Hannifin", fiscal: fy26Guide.fiscal, grain: "Forward Full Year", category: "Guidance", metric: "Free cash flow guidance", value: "N/A", unit: "USD millions", basis: "Not disclosed", source: "PH25_ER", page: 1, notes: "No initial FY2026 free-cash-flow range in the supplied release." });

const fy27Guide = { fiscal: "FY2027 initial guidance issued 2026-08-06", source: "PH26_ER" };
addGuidanceRange({ ...fy27Guide, metric: "Reported sales growth", low: 5.5, high: 8.5, unit: "%", basis: "Reported guidance", page: 2, notes: "Excludes pending Filtration Group and CIRCOR Aerospace acquisitions." });
addGuidanceRange({ ...fy27Guide, metric: "Organic sales growth", low: 5.5, high: 8.5, unit: "%", basis: "Adjusted (non-GAAP) guidance", page: 2, notes: "Excludes pending Filtration Group and CIRCOR Aerospace acquisitions." });
addGuidanceRange({ ...fy27Guide, metric: "Segment operating margin", low: 24.5, high: 24.9, unit: "%", basis: "Reported guidance", page: 2 });
addGuidanceRange({ ...fy27Guide, metric: "Adjusted segment operating margin", low: 27.5, high: 27.9, unit: "%", basis: "Adjusted (non-GAAP) guidance", page: 2 });
addGuidanceRange({ ...fy27Guide, metric: "Diluted EPS", low: 30.00, high: 31.00, unit: "USD/share", basis: "Reported guidance", page: 2 });
addGuidanceRange({ ...fy27Guide, metric: "Adjusted diluted EPS", low: 34.25, high: 35.25, unit: "USD/share", basis: "Adjusted (non-GAAP) guidance", page: 2 });
addGuidanceRange({ fiscal: fy27Guide.fiscal, metric: "Free cash flow", low: 3400, high: 3900, unit: "USD millions", basis: "Adjusted (non-GAAP) guidance", source: "PH26_PRES", page: 14, notes: "Approximately 100% conversion assumption." });

const peerMetrics = [
  ["Eaton", "Q2 2026 ended 2026-06-30", "Quarter (Q2)", "Growth", "Net sales", 8531, "USD millions", "Reported (GAAP)", "21%", "ETN26Q2_ER", "N/A (HTML)", ""],
  ["Eaton", "Q2 2026 ended 2026-06-30", "Quarter (Q2)", "Growth", "Reported sales growth", 21, "%", "Reported", "21%", "ETN26Q2_ER", "N/A (HTML)", ""],
  ["Eaton", "Q2 2026 ended 2026-06-30", "Quarter (Q2)", "Growth", "Organic sales growth", 14, "%", "Adjusted (non-GAAP)", "14%", "ETN26Q2_ER", "N/A (HTML)", ""],
  ["Eaton", "Q2 2026 ended 2026-06-30", "Quarter (Q2)", "Growth", "Acquisition contribution", 7, "%", "Growth bridge", "N/A", "ETN26Q2_ER", "N/A (HTML)", ""],
  ["Eaton", "Q2 2026 ended 2026-06-30", "Quarter (Q2)", "Profitability", "Segment operating margin", 23.1, "%", "Reported segment measure", "-80 bps", "ETN26Q2_ER", "N/A (HTML)", "Down 80 bps year over year; 10 bps above guidance high end."],
  ["Eaton", "Q2 2026 ended 2026-06-30", "Quarter (Q2)", "Cash Flow", "Operating cash flow", 1127, "USD millions", "Reported (GAAP)", "23%", "ETN26Q2_ER", "N/A (HTML)", ""],
  ["Eaton", "Q2 2026 ended 2026-06-30", "Quarter (Q2)", "Cash Flow", "Free cash flow", 874, "USD millions", "Adjusted (non-GAAP)", "22%", "ETN26Q2_ER", "N/A (HTML)", "FCF margin not disclosed; no estimate made."],
  ["Eaton", "Q2 2026 ended 2026-06-30", "Quarter (Q2)", "Profitability", "Diluted EPS", 2.11, "USD/share", "Reported (GAAP)", "N/A", "ETN26Q2_ER", "N/A (HTML)", ""],
  ["Eaton", "Q2 2026 ended 2026-06-30", "Quarter (Q2)", "Profitability", "Adjusted diluted EPS", 3.15, "USD/share", "Adjusted (non-GAAP)", "N/A", "ETN26Q2_ER", "N/A (HTML)", ""],
  ["Eaton", "Q2 2026 ended 2026-06-30", "Quarter (Q2)", "Orders / Backlog", "Electrical sector backlog growth", 43, "%", "Reported", "43%", "ETN26Q2_ER", "N/A (HTML)", "Headline total Electrical sector."],
  ["Eaton", "Q2 2026 ended 2026-06-30", "Quarter (Q2)", "Orders / Backlog", "Aerospace backlog growth", 28, "%", "Reported", "28%", "ETN26Q2_ER", "N/A (HTML)", ""],
  ["Eaton", "FY2026 current guidance issued 2026-07-31", "Forward Full Year", "Guidance", "Organic sales growth guidance - low", 11, "%", "Adjusted (non-GAAP) guidance", "N/A", "ETN26Q2_ER", "N/A (HTML)", ""],
  ["Eaton", "FY2026 current guidance issued 2026-07-31", "Forward Full Year", "Guidance", "Organic sales growth guidance - high", 13, "%", "Adjusted (non-GAAP) guidance", "N/A", "ETN26Q2_ER", "N/A (HTML)", ""],
  ["Eaton", "FY2026 current guidance issued 2026-07-31", "Forward Full Year", "Guidance", "Segment operating margin guidance - low", 24.1, "%", "Reported segment guidance", "N/A", "ETN26Q2_ER", "N/A (HTML)", ""],
  ["Eaton", "FY2026 current guidance issued 2026-07-31", "Forward Full Year", "Guidance", "Segment operating margin guidance - high", 24.5, "%", "Reported segment guidance", "N/A", "ETN26Q2_ER", "N/A (HTML)", ""],
  ["Honeywell Aerospace", "Q2 2026 ended 2026-06-27", "Quarter (Q2)", "Growth", "Net sales", 4522, "USD millions", "Reported (GAAP)", "5%", "HONA26Q2_ER", "N/A (HTML)", ""],
  ["Honeywell Aerospace", "Q2 2026 ended 2026-06-27", "Quarter (Q2)", "Growth", "Reported sales growth", 5, "%", "Reported", "5%", "HONA26Q2_ER", "N/A (HTML)", ""],
  ["Honeywell Aerospace", "Q2 2026 ended 2026-06-27", "Quarter (Q2)", "Growth", "Organic sales growth", 5, "%", "Adjusted (non-GAAP)", "5%", "HONA26Q2_ER", "N/A (HTML)", ""],
  ["Honeywell Aerospace", "Q2 2026 ended 2026-06-27", "Quarter (Q2)", "Profitability", "Adjusted EBIT", 995, "USD millions", "Adjusted (non-GAAP)", "-7%", "HONA26Q2_ER", "N/A (HTML)", "Adjusted EBIT margin rate not disclosed; no estimate made."],
  ["Honeywell Aerospace", "Q2 2026 ended 2026-06-27", "Quarter (Q2)", "Profitability", "Adjusted diluted EPS", 1.87, "USD/share", "Adjusted (non-GAAP)", "-32%", "HONA26Q2_ER", "N/A (HTML)", "Prior-period EPS uses pro forma share count described by company."],
  ["Honeywell Aerospace", "Q2 2026 ended 2026-06-27", "Quarter (Q2)", "Orders / Backlog", "Backlog", 18154, "USD millions", "Reported", "9%", "HONA26Q2_ER", "N/A (HTML)", ""],
  ["Honeywell Aerospace", "Q2 2026 ended 2026-06-27", "Quarter (Q2)", "Orders / Backlog", "Trailing 12-month order growth", 8, "%", "Reported", "8%", "HONA26Q2_ER", "N/A (HTML)", "Led by Defense and Space."],
  ["Honeywell Aerospace", "FY2026 current guidance issued 2026-08-05", "Forward Full Year", "Guidance", "Organic sales growth guidance - low", 4, "%", "Adjusted (non-GAAP) guidance", "N/A", "HONA26Q2_ER", "N/A (HTML)", "Revised down from 7%-9%."],
  ["Honeywell Aerospace", "FY2026 current guidance issued 2026-08-05", "Forward Full Year", "Guidance", "Organic sales growth guidance - high", 5, "%", "Adjusted (non-GAAP) guidance", "N/A", "HONA26Q2_ER", "N/A (HTML)", "Revised down from 7%-9%."],
  ["Honeywell Aerospace", "FY2026 current guidance issued 2026-08-05", "Forward Full Year", "Guidance", "Pro forma standalone adjusted EBIT guidance - low", 4350, "USD millions", "Adjusted (non-GAAP) guidance", "N/A", "HONA26Q2_ER", "N/A (HTML)", ""],
  ["Honeywell Aerospace", "FY2026 current guidance issued 2026-08-05", "Forward Full Year", "Guidance", "Pro forma standalone adjusted EBIT guidance - high", 4450, "USD millions", "Adjusted (non-GAAP) guidance", "N/A", "HONA26Q2_ER", "N/A (HTML)", ""],
  ["Moog", "FY2026 Q3 ended 2026-06-27", "Quarter (Q3)", "Growth", "Net sales", 1116.545, "USD millions", "Reported (GAAP)", "15%", "MOG26Q3_ER", 5, "Exact detailed-table value, normalized from USD thousands to USD millions."],
  ["Moog", "FY2026 Q3 ended 2026-06-27", "Quarter (Q3)", "Growth", "Reported sales growth", 15, "%", "Reported", "15%", "MOG26Q3_ER", 1, "Organic growth not disclosed; no estimate made."],
  ["Moog", "FY2026 Q3 ended 2026-06-27", "Quarter (Q3)", "Profitability", "Operating margin", 15.8, "%", "Reported", "430 bps", "MOG26Q3_ER", 1, "Includes tariff-refund claims and absence of prior-year charges."],
  ["Moog", "FY2026 Q3 ended 2026-06-27", "Quarter (Q3)", "Profitability", "Adjusted operating margin", 16.4, "%", "Adjusted (non-GAAP)", "280 bps", "MOG26Q3_ER", 1, "Tariff refund claims accounted for 270 bps of incremental margin."],
  ["Moog", "FY2026 Q3 ended 2026-06-27", "Quarter (Q3)", "Profitability", "Adjusted diluted EPS", 3.72, "USD/share", "Adjusted (non-GAAP)", "60%", "MOG26Q3_ER", 1, ""],
  ["Moog", "FY2026 Q3 ended 2026-06-27", "Quarter (Q3)", "Cash Flow", "Free cash flow", 132.581, "USD millions", "Adjusted (non-GAAP)", "$40m", "MOG26Q3_ER", 11, ""],
  ["Moog", "FY2026 Q3 ended 2026-06-27", "Quarter (Q3)", "Cash Flow", "Free cash flow conversion", 111, "%", "Adjusted (non-GAAP)", "N/A", "MOG26Q3_ER", 11, "Quarter conversion; company defines as FCF divided by adjusted net earnings."],
  ["Moog", "FY2026 Q3 ended 2026-06-27", "Quarter (Q3)", "Orders / Backlog", "Twelve-month backlog", 3300, "USD millions", "Reported", "23%", "MOG26Q3_ER", 1, ""],
  ["Moog", "FY2026 current guidance issued 2026-07-31", "Forward Full Year", "Guidance", "Adjusted operating margin guidance", 14.1, "%", "Adjusted (non-GAAP) guidance", "N/A", "MOG26Q3_ER", 2, "Point guidance; organic-growth guidance not disclosed."],
  ["Moog", "FY2026 current guidance issued 2026-07-31", "Forward Full Year", "Guidance", "Free cash flow conversion guidance", 70, "%", "Adjusted (non-GAAP) guidance", "N/A", "MOG26Q3_ER", 2, ""],
];
for (const [company, fiscal, grain, category, metric, value, unit, basis, yoy, source, page, notes] of peerMetrics) {
  addMetric({ company, fiscal, grain, category, metric, value, unit, basis, yoy, source, page, notes });
}

const disclosedEndMarketMetrics = [
  ["Parker-Hannifin", "FY2026 ended 2026-06-30", "Full Year", "Aerospace & Defense", "Revenue exposure", 37, "% of sales (approximately)", "Company-disclosed", "N/A", "PH26_PRES", 13, "Includes aerospace and defense exposure within Industrial."],
  ["Parker-Hannifin", "FY2026 ended 2026-06-30", "Full Year", "In-Plant / General Industrial", "Revenue exposure", 20, "% of sales (approximately)", "Company-disclosed", "N/A", "PH26_PRES", 13, ""],
  ["Parker-Hannifin", "FY2026 ended 2026-06-30", "Full Year", "Transportation", "Revenue exposure", 14, "% of sales (approximately)", "Company-disclosed", "N/A", "PH26_PRES", 13, ""],
  ["Parker-Hannifin", "FY2026 ended 2026-06-30", "Full Year", "Off-Highway", "Revenue exposure", 13, "% of sales (approximately)", "Company-disclosed", "N/A", "PH26_PRES", 13, ""],
  ["Parker-Hannifin", "FY2026 ended 2026-06-30", "Full Year", "Energy", "Revenue exposure", 7, "% of sales (approximately)", "Company-disclosed", "N/A", "PH26_PRES", 13, ""],
  ["Parker-Hannifin", "FY2026 ended 2026-06-30", "Full Year", "HVAC / Refrigeration", "Revenue exposure", 4, "% of sales (approximately)", "Company-disclosed", "N/A", "PH26_PRES", 13, ""],
  ["Parker-Hannifin", "FY2026 / FY2027 call", "Company Commentary", "Data Centers", "Revenue exposure", 1.5, "% of sales (approximately)", "Company-disclosed", "N/A", "PH26_CALL", "N/A (HTML)", "Management said prior disclosure was 1%; data centers remain too small for a formal vertical."],
  ["Honeywell Aerospace", "Q2 2026 ended 2026-06-27", "Quarter (Q2)", "Commercial Original Equipment", "End-market sales", 679, "USD millions", "Reported", "6%", "HONA26Q2_ER", "N/A (HTML)", "Quarterly dollars; not an annual exposure percentage."],
  ["Honeywell Aerospace", "Q2 2026 ended 2026-06-27", "Quarter (Q2)", "Commercial Aftermarket", "End-market sales", 2026, "USD millions", "Reported", "8%", "HONA26Q2_ER", "N/A (HTML)", "Quarterly dollars; not an annual exposure percentage."],
  ["Honeywell Aerospace", "Q2 2026 ended 2026-06-27", "Quarter (Q2)", "Defense & Space", "End-market sales", 1817, "USD millions", "Reported", "3%", "HONA26Q2_ER", "N/A (HTML)", "Quarterly dollars; not an annual exposure percentage."],
  ["Moog", "FY2026 Q3 ended 2026-06-27", "Quarter (Q3)", "Space & Defense", "Segment sales", 336.095, "USD millions", "Reported", "17%", "MOG26Q3_ER", 7, "Exact detailed-table value, normalized from USD thousands."],
  ["Moog", "FY2026 Q3 ended 2026-06-27", "Quarter (Q3)", "Military Aircraft", "Segment sales", 245.164, "USD millions", "Reported", "9%", "MOG26Q3_ER", 7, "Exact detailed-table value, normalized from USD thousands."],
  ["Moog", "FY2026 Q3 ended 2026-06-27", "Quarter (Q3)", "Commercial Aircraft", "Segment sales", 253.569, "USD millions", "Reported", "17%", "MOG26Q3_ER", 7, "Exact detailed-table value, normalized from USD thousands."],
  ["Moog", "FY2026 Q3 ended 2026-06-27", "Quarter (Q3)", "Industrial", "Segment sales", 281.717, "USD millions", "Reported", "18%", "MOG26Q3_ER", 7, "Exact detailed-table value, normalized from USD thousands."],
];
for (const [company, fiscal, grain, endMarket, metric, value, unit, basis, yoy, source, page, notes] of disclosedEndMarketMetrics) {
  addMetric({ company, fiscal, grain, category: "End-market exposure", metric, segment: endMarket, endMarket, value, unit, basis, yoy, source, page, notes });
}

const externalMetrics = [
  ["Aerospace & Defense industry", "2025 performance / 2026 outlook", "Industry Research", "Commercial aerospace", "Commercial aircraft backlog", 14854, "aircraft", "Third-party research", "PWC_AD26", 22, "Backlog as of 2025-12-31; more than ten years of output at current production rates."],
  ["Aerospace & Defense industry", "2025 performance / 2026 outlook", "Industry Research", "Commercial aerospace", "Commercial aircraft backlog value", 1.1, "USD trillions", "Third-party research", "PWC_AD26", 21, "Record 2025 backlog value."],
  ["Aerospace & Defense industry", "2025 performance / 2026 outlook", "Industry Research", "Commercial aerospace", "Revenue passenger kilometer growth", 5.3, "%", "Third-party research", "PWC_AD26", 22, "2025 record; IATA source as cited by PwC."],
  ["Aerospace & Defense industry", "2025 performance / 2026 outlook", "Industry Research", "Defense", "Defense backlog growth", 14, "%", "Third-party research", "PWC_AD26", 27, "2025 growth; backlog rose more than 50% over three years."],
  ["Commercial aerospace industry", "Survey run May 2026", "Industry Research", "Demand risk", "Respondents expecting aircraft and engine shortage at least one more year", 94, "%", "Third-party survey", "MCK_AW26", 3, "More than 150 industry leaders surveyed."],
  ["Commercial aerospace industry", "Survey run May 2026", "Industry Research", "Demand risk", "Respondents expecting below-baseline growth", 77, "%", "Third-party survey", "MCK_AW26", 4, "Below the historical 3%-5% RPK CAGR baseline over the next two to three years."],
  ["Commercial aerospace industry", "Survey run May 2026", "Industry Research", "Demand risk", "Respondents viewing a demand slowdown as likely", 47, "%", "Third-party survey", "MCK_AW26", 4, "Demand slowdown defined as growth below the historical 3%-5% RPK CAGR baseline."],
  ["Commercial aerospace industry", "Survey run May 2026", "Industry Research", "Aftermarket", "Aircraft overdue to retire", 3000, "aircraft (approximately)", "Third-party research", "MCK_AW26", 5, "Approximately 2,000 narrowbodies plus 1,000 widebody/regional aircraft based on pre-pandemic retirement rates."],
  ["Manufacturing industry", "2026 outlook", "Industry Research", "Smart manufacturing", "Executives planning at least 20% of improvement budget for smart manufacturing", 80, "%", "Third-party survey", "DELOITTE_MFG26", 3, "Survey of 600 manufacturing executives."],
  ["Manufacturing industry", "As of July 2025 / 2026 outlook", "Industry Research", "Semiconductors", "Announced private-sector US chipmaking commitments", 500, "USD billions (more than)", "Third-party research", "DELOITTE_MFG26", 6, "Projected to support a tripling of domestic capacity by 2032."],
  ["Global industrials", "2H 2026 outlook", "Industry Research", "Strategic reindustrialization", "Organizations citing sovereign aerospace and defense manufacturing capability as critical", 77, "%", "Third-party survey cited by UOB", "UOB_2H26", 9, "Capgemini survey, N=1,300 executives, February 2024."],
];
for (const [company, fiscal, grain, endMarket, metric, value, unit, basis, source, page, notes] of externalMetrics) {
  addMetric({ company, fiscal, grain, category: "External research", metric, segment: "Industry", endMarket, value, unit, basis, source, page, notes });
}

// --------------------------- Cover ---------------------------
{
  const s = sheets.Cover;
  writeTitle(
    s,
    "Parker-Hannifin Industrial Earnings Analysis Framework",
    "Reusable, source-audited dataset and operating-analysis framework | As of 2026-08-19 | No valuation or investment recommendation",
    "H",
  );
  s.getRange("A4:H4").merge();
  s.getRange("A4").values = [["Decision frame"]];
  s.getRange("A4:H4").format = { fill: palette.teal, font: { bold: true, color: palette.white, size: 12 } };
  const questions = [
    ["1", "Is the company growing?", "Sales, organic growth, and segment growth"],
    ["2", "Is the growth high quality?", "Organic vs. acquisition, FX, divestitures, price/volume evidence, orders and backlog"],
    ["3", "Is growth converting into profit and cash?", "Reported/adjusted segment margin, EPS, operating cash flow, and free cash flow"],
    ["4", "Which segments and end markets drive the future?", "Segment trends, end-market exposure, and management guidance"],
    ["5", "Is guidance credible?", "Initial guidance vs. actual and management vs. external research"],
  ];
  s.getRange("A5:C9").values = questions;
  s.getRange("A5:A9").format = { fill: palette.lightBlue, font: { bold: true, color: palette.navy }, horizontalAlignment: "center" };
  s.getRange("A5:C9").format.borders = { preset: "all", style: "thin", color: palette.border };
  s.getRange("B5:C9").format.wrapText = true;

  writeSection(s, 11, "Workbook map", "H");
  const mapRows = [
    ["1", "Source Inventory", "Document-level audit trail, URLs, local paths, status, and best-use notes"],
    ["2", "Master Dataset", "One metric per company-period-segment row using the requested normalized schema"],
    ["3-4b", "Parker trends, segments, growth evidence", "Three-year operating view and qualitative evidence where decomposition is unavailable"],
    ["5-9", "Peers, end markets, adjustments, guidance, external views", "Comparable facts with period/definition caveats"],
    ["10-11", "Chart specifications and article outline", "No charts and no full article have been produced"],
    ["Checks", "Audit checks", "Completeness, unit, period, formula, and comparison caveats"],
  ];
  s.getRange("A12:C17").values = mapRows;
  s.getRange("A12:C17").format.borders = { preset: "all", style: "thin", color: palette.border };
  s.getRange("A12:A17").format = { fill: palette.paleBlue, font: { bold: true, color: palette.navy }, horizontalAlignment: "center" };
  s.getRange("B12:C17").format.wrapText = true;

  writeSection(s, 19, "Critical limitations", "H");
  const limitations = [
    ["FY2026 10-K", "Unavailable as of 2026-08-19 and not supplied. Footnote, accounting-policy, pension, tax, legal, and full balance-sheet diligence remain open."],
    ["Peer periods", "Parker is FY2026 full year; Eaton and Honeywell Aerospace are calendar Q2 2026; Moog is fiscal Q3 2026. The workbook never treats these as equal-duration periods."],
    ["HTML pages", "Eaton, Honeywell Aerospace, and the transcript have no canonical page numbers; Page is marked N/A (HTML), not guessed."],
    ["External research", "The supplied third-party reports are industry research, not Parker-specific sell-side coverage. They are kept separate from company facts."],
    ["Missing metrics", "N/A means the supplied source did not disclose the metric. No country detail, price/volume split, or peer rate is manufactured."],
  ];
  s.getRange("A20:B24").values = limitations;
  s.getRange("A20:B24").format.borders = { preset: "all", style: "thin", color: palette.border };
  s.getRange("A20:A24").format = { fill: palette.paleGold, font: { bold: true, color: palette.navy } };
  s.getRange("B20:B24").format.wrapText = true;

  writeSection(s, 26, "Notation and calculation rules", "H");
  const notation = [
    ["LSD", "Low Single Digit", "Preserved as management wording; not converted to an exact percentage."],
    ["MSD", "Mid Single Digit", "Preserved as management wording; not converted to an exact percentage."],
    ["HSD", "High Single Digit", "Preserved as management wording; not converted to an exact percentage."],
    ["DD", "Double Digit", "Preserved as management wording; not converted to an exact percentage."],
    ["Percent storage", "8.3 means 8.3%", "The Master Dataset stores percent values in percent units, with Unit = %."],
    ["Derived values", "Formula-based and labeled", "Midpoints, EPS gaps, percentage differences, and basis-point differences are formulas."],
  ];
  s.getRange("A27:C32").values = notation;
  s.getRange("A27:C32").format.borders = { preset: "all", style: "thin", color: palette.border };
  s.getRange("A27:A32").format = { fill: palette.lightBlue, font: { bold: true, color: palette.navy } };
  s.getRange("B27:C32").format.wrapText = true;

  setWidths(s, [14, 34, 72, 4, 14, 14, 14, 14]);
  s.freezePanes.freezeRows(2);
  styleBase(s);
}

// ---------------------- Source Inventory ----------------------
{
  const s = sheets["1 Source Inventory"];
  writeTitle(s, "Deliverable 1 - Source Inventory", "Every supplied document is classified, traceable, and separated into company-issued facts versus third-party research.", "M");
  const headers = ["Source ID", "Company / coverage", "Document title", "Document type", "Reporting period", "Publication date", "Source organization", "Issuer / third-party", "Local file", "Pages", "Source URL", "Status", "Best use / notes"];
  writeHeader(s, 4, headers);
  const end = writeRows(s, 5, sourceInventory);
  wrapColumns(s, ["B", "C", "D", "E", "G", "H", "I", "K", "L", "M"], 5, end);
  setWidths(s, [16, 24, 48, 23, 34, 16, 29, 24, 54, 12, 58, 26, 62]);
  s.getRange(`J5:J${end}`).format.horizontalAlignment = "center";
  s.getRange(`L5:L${end}`).conditionalFormats.add("containsText", { text: "Unavailable", format: { fill: palette.paleRed, font: { color: palette.red, bold: true } } });
  s.freezePanes.freezeRows(4);
  styleBase(s);
}

// ----------------------- Master Dataset -----------------------
let masterStartRow = 5;
let masterEndRow = 0;
const masterRowNumbers = new Map();
function masterKey(row) {
  return [row.company, row.fiscal, row.grain, row.category, row.metric, row.segment, row.endMarket, row.basis].join("||");
}
function findMasterRow(query) {
  const matches = [];
  masterRows.forEach((row, index) => {
    const ok = Object.entries(query).every(([k, v]) => row[k] === v);
    if (ok) matches.push(masterStartRow + index);
  });
  if (matches.length !== 1) {
    throw new Error(`Expected one master row for ${JSON.stringify(query)}, found ${matches.length}`);
  }
  return matches[0];
}
function masterFormula(query) {
  return `='2 Master Dataset'!H${findMasterRow(query)}`;
}

{
  const s = sheets["2 Master Dataset"];
  writeTitle(s, "Deliverable 2 - Master Structured Dataset", "One row = one metric for one company, period, and segment/end market where relevant. Facts, units, basis, source, and page remain explicit.", "N");
  s.getRange("A3:N3").merge();
  s.getRange("A3").values = [["Important: Percent values are stored in percent units (for example, 8.3 = 8.3%). N/A means not disclosed in the supplied source; no estimate was inserted."]];
  s.getRange("A3:N3").format = { fill: palette.paleGold, font: { color: palette.navy, italic: true }, wrapText: true };
  const headers = ["Company", "Fiscal Period", "Quarter/Full Year", "Metric Category", "Metric", "Segment", "End Market", "Value", "Unit", "Reported/Adjusted", "YoY Change", "Source", "Page", "Notes"];
  writeHeader(s, 4, headers);
  const matrix = masterRows.map((r) => [r.company, r.fiscal, r.grain, r.category, r.metric, r.segment, r.endMarket, r.value, r.unit, r.basis, r.yoy, r.source, r.page, r.notes]);
  masterEndRow = writeRows(s, masterStartRow, matrix);
  masterRows.forEach((row, index) => masterRowNumbers.set(masterKey(row), masterStartRow + index));
  wrapColumns(s, ["A", "B", "C", "D", "E", "F", "G", "I", "J", "K", "L", "M", "N"], masterStartRow, masterEndRow);
  s.getRange(`H${masterStartRow}:H${masterEndRow}`).format.numberFormat = "#,##0.00;[Red](#,##0.00);-";
  setWidths(s, [24, 34, 20, 22, 42, 28, 28, 16, 20, 30, 16, 16, 14, 62]);
  s.freezePanes.freezeRows(4);
  s.freezePanes.freezeColumns(2);
  styleBase(s);
}

// ---------------------- Parker 3Y Trend ----------------------
{
  const s = sheets["3 Parker 3Y Trend"];
  writeTitle(s, "Deliverable 3 - Parker Three-Year Trend", "Annual periods only. Reported and adjusted measures are separate; all displayed values link back to the Master Dataset.", "H");
  const headers = ["Metric", "FY2024", "FY2025", "FY2026", "Unit", "Basis", "Interpretation", "Source rows"];
  writeHeader(s, 4, headers);
  const rows = [
    ["Net sales", "USD millions", "Reported (GAAP)", "FY2025 contraction was modest; FY2026 accelerated sharply."],
    ["Reported sales growth", "%", "Reported", "Headline growth includes acquisitions, FX, and divestitures."],
    ["Organic sales growth", "%", "Adjusted (non-GAAP)", "Underlying growth rose from 1.3% in FY2025 to 6.6% in FY2026."],
    ["Acquisition contribution", "%", "Growth bridge", "FY2025 was not separately disclosed; FY2026 contribution was 1.2%."],
    ["Currency / FX contribution", "%", "Growth bridge", "FX moved from a slight headwind to a 1.2-point tailwind."],
    ["Divestiture contribution", "%", "Growth bridge", "Portfolio exits reduced reported growth in each year."],
    ["Segment operating margin", "%", "Reported", "Reported total segment margin expanded each year."],
    ["Adjusted segment operating margin", "%", "Adjusted (non-GAAP)", "Adjusted margin reached 27.3% in FY2026."],
    ["Net income attributable to common shareholders", "USD millions", "Reported (GAAP)", "FY2025 included large divestiture/tax effects that compress comparability."],
    ["Adjusted net income", "USD millions", "Adjusted (non-GAAP)", "Adjusted net income grew strongly in FY2026."],
    ["Diluted EPS", "USD/share", "Reported (GAAP)", "Reported EPS is affected by adjustment timing and share count."],
    ["Adjusted diluted EPS", "USD/share", "Adjusted (non-GAAP)", "Adjusted EPS rose 18% in FY2026."],
    ["Operating cash flow", "USD millions", "Reported (GAAP)", "Operating cash flow reached $4.364bn in FY2026."],
    ["Operating cash flow margin", "%", "Disclosed ratio", "Cash conversion improved across the three years."],
    ["Free cash flow", "USD millions", "Adjusted (non-GAAP)", "FCF rose from $2.984bn to $3.905bn."],
    ["Free cash flow margin", "%", "Adjusted (non-GAAP)", "FY2024 margin was not disclosed; no estimate made."],
    ["Free cash flow conversion", "%", "Adjusted (non-GAAP)", "Conversion rose above 100% in FY2026."],
    ["Capital expenditures", "USD millions", "Reported (GAAP cash flow)", "CapEx increased while remaining near management's normal intensity."],
    ["Dividends paid", "USD millions", "Reported (GAAP cash flow)", "Dividends increased each year."],
    ["Share repurchases", "USD millions", "Company-disclosed rounded amount", "FY2024 was not separately disclosed; FY2025 and FY2026 amounts are rounded."],
    ["Acquisition cash spending", "USD millions", "Reported (GAAP cash flow)", "FY2026 includes the Curtis Instruments acquisition."],
    ["Net debt / adjusted EBITDA TTM", "x", "Adjusted (non-GAAP)", "Leverage fell to 1.4x before the pending acquisitions."],
  ];
  const values = rows.map((r) => [r[0], null, null, null, r[1], r[2], r[3], ""]);
  const end = writeRows(s, 5, values);
  const fiscalPeriods = ["FY2024 ended 2024-06-30", "FY2025 ended 2025-06-30", "FY2026 ended 2026-06-30"];
  const formulas = rows.map((r) => fiscalPeriods.map((fiscal) => masterFormula({ company: "Parker-Hannifin", fiscal, grain: "Full Year", metric: r[0], segment: "Total Company" })));
  s.getRange(`B5:D${end}`).formulas = formulas;
  const refs = rows.map((r) => fiscalPeriods.map((fiscal) => {
    const row = findMasterRow({ company: "Parker-Hannifin", fiscal, grain: "Full Year", metric: r[0], segment: "Total Company" });
    return `Master H${row}`;
  }).join(" | "));
  s.getRange(`H5:H${end}`).values = refs.map((v) => [v]);
  wrapColumns(s, ["A", "F", "G", "H"], 5, end);
  s.getRange(`B5:D${end}`).format.numberFormat = "#,##0.00;[Red](#,##0.00);-";
  setWidths(s, [42, 16, 16, 16, 18, 30, 62, 38]);
  s.freezePanes.freezeRows(4);
  styleBase(s);
}

// ----------------------- Parker Segments -----------------------
{
  const s = sheets["4 Parker Segments"];
  writeTitle(s, "Deliverable 4 - Parker Segment Dataset", "Full-year segment facts only. Margin changes are transparent arithmetic from disclosed current/prior-year margins; management commentary describes the year-end exit condition.", "J");
  const headers = ["Fiscal year", "Segment", "Sales (USDm)", "Organic growth (%)", "Reported margin (%)", "Adjusted margin (%)", "Reported margin change (bps)", "Adjusted margin change (bps)", "Management commentary", "Source / page"];
  writeHeader(s, 4, headers);
  const dataRows = segmentData.map((d) => [d[0], d[1], null, null, null, null, null, null, d[11], `${d[8]} p.${d[9]}/${d[10]}`]);
  const end = writeRows(s, 5, dataRows);
  const metricNames = ["Segment sales", "Segment organic sales growth", "Segment operating margin", "Adjusted segment operating margin", "Reported segment margin change", "Adjusted segment margin change"];
  const formulas = segmentData.map((d) => metricNames.map((metric) => masterFormula({ company: "Parker-Hannifin", fiscal: d[0], grain: "Full Year", metric, segment: d[1] })));
  s.getRange(`C5:H${end}`).formulas = formulas;
  s.getRange(`C5:H${end}`).format.numberFormat = "#,##0.0;[Red](#,##0.0);-";
  wrapColumns(s, ["A", "B", "I", "J"], 5, end);
  setWidths(s, [28, 29, 17, 19, 20, 20, 22, 22, 64, 18]);

  const sectionRow = end + 2;
  writeSection(s, sectionRow, "International regional growth supplement", "J");
  const regionalHeaderRow = sectionRow + 1;
  writeHeader(s, regionalHeaderRow, ["Fiscal year", "Region", "Reported growth (%)", "FX contribution (%)", "Acquisition contribution (%)", "Organic growth (%)", "Source", "Page", "Disclosure limit", "Use"]);
  const regionalRows = regionalData.map((d) => [d[0], d[1], null, null, null, null, d[6], d[7], "No country-level growth disclosed.", "Use region-level trends only; do not infer Japan/China/Korea/India." ]);
  const regionalStart = regionalHeaderRow + 1;
  const regionalEnd = writeRows(s, regionalStart, regionalRows);
  const regionMetrics = ["Regional reported sales growth", "Regional currency / FX contribution", "Regional acquisition contribution", "Regional organic sales growth"];
  s.getRange(`C${regionalStart}:F${regionalEnd}`).formulas = regionalData.map((d) => regionMetrics.map((metric) => masterFormula({ company: "Parker-Hannifin", fiscal: d[0], grain: "Full Year", metric, segment: "International Businesses", endMarket: d[1] })));
  s.getRange(`C${regionalStart}:F${regionalEnd}`).format.numberFormat = "0.0;[Red](0.0);-";
  wrapColumns(s, ["A", "B", "I", "J"], regionalStart, regionalEnd);
  s.freezePanes.freezeRows(4);
  styleBase(s);
}

// ---------------------- Growth Evidence ----------------------
const growthEvidence = [
  ["Aerospace cycle", "FY2026 Aerospace organic growth was 13.4%; Q4 rolling-12-month orders rose 18%; backlog reached $8.5bn.", "PH26_ER", "pp.2-3,6", "High", "Multiple quantitative indicators; long-cycle visibility."],
  ["Broad industrial recovery", "North America Q4 organic growth was 4.9%; management said recovery was broadening and rolling-12-month orders rose 9%.", "PH26_ER / PH26_PRES", "ER p.2; Pres p.10", "Medium", "Strong exit rate, but one quarter and management interpretation."],
  ["APAC electronics demand", "APAC Q4 organic growth was 15.9%; management said international order strength was driven by electronics and in-plant demand.", "PH26_PRES / PH26_CALL", "Pres p.21; Call N/A (HTML)", "Medium", "Clear evidence but concentrated in APAC and the year-end quarter."],
  ["Acquisition growth", "Acquisitions added 1.2 points to FY2026 reported growth; Curtis Instruments was completed for about $1.0bn.", "PH26_ER / PH26_PRES", "ER p.6; Pres p.11", "High", "Explicit growth bridge and capital-deployment disclosure."],
  ["Currency", "FX added 1.2 points to FY2026 reported growth.", "PH26_ER", "p.6", "High", "Explicit growth bridge."],
  ["Divestitures", "Divestitures reduced FY2026 reported growth by 0.7 points.", "PH26_ER", "p.6", "High", "Explicit growth bridge."],
  ["Pricing", "Management described industrial pricing as back to normal and said FY2027 North America growth is all volume; aerospace retained pricing opportunity.", "PH26_CALL", "N/A (HTML)", "Medium", "Qualitative and forward-looking; no FY2026 numeric price split."],
  ["Data centers", "Management said data centers grew nicely, represented about 1.5% of sales, and had good orders for liquid-cooling systems/components.", "PH26_CALL", "N/A (HTML)", "Medium", "Explicit exposure and qualitative order evidence; still a small share."],
  ["Power generation", "Management expects strong, sustained gas-turbine power-generation growth while oil and gas remains flat.", "PH26_PRES / PH26_CALL", "Pres p.13; Call N/A (HTML)", "Medium", "Forward management view; no stand-alone numeric growth contribution."],
  ["Market share gains", "N/A - no quantified Parker market-share gain was disclosed in the supplied materials.", "N/A", "N/A", "Low", "Do not substitute backlog or organic growth for market-share evidence."],
];
{
  const s = sheets["4b Growth Evidence"];
  writeTitle(s, "Growth Quality Evidence Matrix", "Numeric contribution is used only where explicitly disclosed. Qualitative evidence carries a confidence level rather than fake precision.", "F");
  writeHeader(s, 4, ["Growth driver", "Evidence", "Source", "Page", "Confidence", "Why this confidence"]);
  const end = writeRows(s, 5, growthEvidence);
  wrapColumns(s, ["A", "B", "C", "D", "F"], 5, end);
  s.getRange(`E5:E${end}`).conditionalFormats.add("containsText", { text: "High", format: { fill: palette.paleGreen, font: { color: palette.green, bold: true } } });
  s.getRange(`E5:E${end}`).conditionalFormats.add("containsText", { text: "Medium", format: { fill: palette.paleGold, font: { color: palette.navy, bold: true } } });
  s.getRange(`E5:E${end}`).conditionalFormats.add("containsText", { text: "Low", format: { fill: palette.paleRed, font: { color: palette.red, bold: true } } });
  setWidths(s, [28, 78, 24, 24, 14, 54]);
  s.freezePanes.freezeRows(4);
  styleBase(s);
}

// ---------------------- Peer Comparison ----------------------
{
  const s = sheets["5 Peer Comparison"];
  writeTitle(s, "Deliverable 5 - Peer Comparison", "Latest 2026 period available in the supplied files. Periods and metric definitions differ; compare operating signals, not raw rankings.", "Q");
  const headers = ["Company", "Period / grain", "Sales (USDm)", "Total growth (%)", "Organic growth (%)", "Margin metric", "Margin (%)", "Margin change", "FCF (USDm)", "FCF margin (%)", "Adjusted EPS", "EPS growth", "Orders / backlog", "Forward organic guidance", "Forward margin guidance", "Business-mix context", "Comparability caveat"];
  writeHeader(s, 4, headers);
  const peerRows = [
    ["Parker-Hannifin", "FY2026 full year ended 2026-06-30", null, null, null, "Adjusted segment operating margin", null, "+120 bps YoY", null, null, null, "+18%", "Rolling-12-month orders +12%; backlog $12.8bn", "FY2027: 5.5%-8.5% organic", "FY2027 adjusted segment margin 27.5%-27.9%", "Diversified motion/control with ~37% Aerospace & Defense exposure; meaningful industrial breadth.", "Annual period; adjusted segment margin."],
    ["Eaton", "Calendar Q2 2026 ended 2026-06-30", null, null, null, "Reported segment margin", null, "-80 bps YoY", null, "N/A", null, "N/A", "Electrical sector backlog +43%; Aerospace backlog +28%", "FY2026: 11%-13% organic", "FY2026 segment margin 24.1%-24.5%", "Electrical infrastructure/data centers are primary growth engines; aerospace and mobility add mix diversity.", "Quarter only; reported segment margin; acquisition contribution was 7%."],
    ["Honeywell Aerospace", "Calendar Q2 2026 ended 2026-06-27", null, null, null, "Adjusted EBIT margin rate not disclosed", "N/A", "Adjusted EBIT -7%", "N/A", "N/A", null, "-32%", "TTM orders +8%; backlog $18.154bn (+9%)", "FY2026 revised to 4%-5% organic", "Adjusted EBIT dollars $4.35bn-$4.45bn; no margin-rate guidance", "Pure-play aerospace: commercial aftermarket, commercial OE, defense and space.", "New standalone company; pro forma adjustments and spin-off costs reduce comparability."],
    ["Moog", "Fiscal Q3 2026 ended 2026-06-27", null, null, "N/A", "Adjusted operating margin", null, "+280 bps YoY", null, "N/A", null, "+60%", "Twelve-month backlog $3.3bn (+23%)", "Organic guidance not disclosed", "FY2026 adjusted operating margin 14.1%", "Precision motion/control across Space & Defense, Military Aircraft, Commercial Aircraft and Industrial.", "Quarter only; 270 bps of incremental adjusted margin came from tariff refund claims."],
  ];
  const end = writeRows(s, 5, peerRows);
  const rowNums = [5, 6, 7, 8];
  // Sales
  s.getRange("C5:C8").formulas = [
    [masterFormula({ company: "Parker-Hannifin", fiscal: "FY2026 ended 2026-06-30", grain: "Full Year", metric: "Net sales", segment: "Total Company" })],
    [masterFormula({ company: "Eaton", fiscal: "Q2 2026 ended 2026-06-30", grain: "Quarter (Q2)", metric: "Net sales" })],
    [masterFormula({ company: "Honeywell Aerospace", fiscal: "Q2 2026 ended 2026-06-27", grain: "Quarter (Q2)", metric: "Net sales" })],
    [masterFormula({ company: "Moog", fiscal: "FY2026 Q3 ended 2026-06-27", grain: "Quarter (Q3)", metric: "Net sales" })],
  ];
  s.getRange("D5:D8").formulas = [
    [masterFormula({ company: "Parker-Hannifin", fiscal: "FY2026 ended 2026-06-30", grain: "Full Year", metric: "Reported sales growth", segment: "Total Company" })],
    [masterFormula({ company: "Eaton", fiscal: "Q2 2026 ended 2026-06-30", grain: "Quarter (Q2)", metric: "Reported sales growth" })],
    [masterFormula({ company: "Honeywell Aerospace", fiscal: "Q2 2026 ended 2026-06-27", grain: "Quarter (Q2)", metric: "Reported sales growth" })],
    [masterFormula({ company: "Moog", fiscal: "FY2026 Q3 ended 2026-06-27", grain: "Quarter (Q3)", metric: "Reported sales growth" })],
  ];
  s.getRange("E5:E7").formulas = [
    [masterFormula({ company: "Parker-Hannifin", fiscal: "FY2026 ended 2026-06-30", grain: "Full Year", metric: "Organic sales growth", segment: "Total Company" })],
    [masterFormula({ company: "Eaton", fiscal: "Q2 2026 ended 2026-06-30", grain: "Quarter (Q2)", metric: "Organic sales growth" })],
    [masterFormula({ company: "Honeywell Aerospace", fiscal: "Q2 2026 ended 2026-06-27", grain: "Quarter (Q2)", metric: "Organic sales growth" })],
  ];
  s.getRange("G5:G8").formulas = [
    [masterFormula({ company: "Parker-Hannifin", fiscal: "FY2026 ended 2026-06-30", grain: "Full Year", metric: "Adjusted segment operating margin", segment: "Total Company" })],
    [masterFormula({ company: "Eaton", fiscal: "Q2 2026 ended 2026-06-30", grain: "Quarter (Q2)", metric: "Segment operating margin" })],
    ["=\"N/A\""],
    [masterFormula({ company: "Moog", fiscal: "FY2026 Q3 ended 2026-06-27", grain: "Quarter (Q3)", metric: "Adjusted operating margin" })],
  ];
  s.getRange("I5:I8").formulas = [
    [masterFormula({ company: "Parker-Hannifin", fiscal: "FY2026 ended 2026-06-30", grain: "Full Year", metric: "Free cash flow", segment: "Total Company" })],
    [masterFormula({ company: "Eaton", fiscal: "Q2 2026 ended 2026-06-30", grain: "Quarter (Q2)", metric: "Free cash flow" })],
    ["=\"N/A\""],
    [masterFormula({ company: "Moog", fiscal: "FY2026 Q3 ended 2026-06-27", grain: "Quarter (Q3)", metric: "Free cash flow" })],
  ];
  s.getRange("J5").formulas = [[masterFormula({ company: "Parker-Hannifin", fiscal: "FY2026 ended 2026-06-30", grain: "Full Year", metric: "Free cash flow margin", segment: "Total Company" })]];
  s.getRange("K5:K8").formulas = [
    [masterFormula({ company: "Parker-Hannifin", fiscal: "FY2026 ended 2026-06-30", grain: "Full Year", metric: "Adjusted diluted EPS", segment: "Total Company" })],
    [masterFormula({ company: "Eaton", fiscal: "Q2 2026 ended 2026-06-30", grain: "Quarter (Q2)", metric: "Adjusted diluted EPS" })],
    [masterFormula({ company: "Honeywell Aerospace", fiscal: "Q2 2026 ended 2026-06-27", grain: "Quarter (Q2)", metric: "Adjusted diluted EPS" })],
    [masterFormula({ company: "Moog", fiscal: "FY2026 Q3 ended 2026-06-27", grain: "Quarter (Q3)", metric: "Adjusted diluted EPS" })],
  ];
  s.getRange(`C5:K${end}`).format.numberFormat = "#,##0.0;[Red](#,##0.0);-";
  wrapColumns(s, ["A", "B", "F", "H", "L", "M", "N", "O", "P", "Q"], 5, end);
  setWidths(s, [23, 34, 15, 16, 17, 30, 15, 18, 15, 17, 15, 15, 40, 32, 36, 60, 58]);
  s.getRange("A10:Q12").merge();
  s.getRange("A10").values = [["Interpretation: Parker's annual 6.6% organic growth and 27.3% adjusted segment margin show strong full-year conversion, but Eaton's Q2 growth reflects a different mix and a 7-point acquisition contribution; Honeywell Aerospace is navigating standalone costs and supply constraints; Moog's margin expansion was heavily influenced by tariff refunds. No company is ranked solely on one growth rate."]];
  s.getRange("A10:Q12").format = { fill: palette.paleGold, font: { color: palette.navy, italic: true }, wrapText: true, borders: { preset: "outside", style: "thin", color: palette.gold } };
  s.freezePanes.freezeRows(4);
  styleBase(s);
}

// ------------------------- End Markets -------------------------
const endMarketRows = [
  ["Parker-Hannifin", "Aerospace & Defense", "~37% of FY2026 sales", "High", "Aerospace organic growth 13.4%; record $8.5bn aerospace backlog", "+HSD FY2027", "Robust Commercial OEM; sustained Aftermarket growth; global defense spending driving stronger growth", "Build-rate increases, aging fleet/MRO, defense budgets and programs", "PH26_PRES", "p.13", "High", "Includes aerospace and defense exposure within Industrial."],
  ["Parker-Hannifin", "In-Plant / General Industrial", "~20% of FY2026 sales", "High", "Demand improving; distribution orders strengthened in Q4", "+MSD FY2027", "Gradual acceleration on broadening recovery; capital investment spending continues", "Distribution, automation and customer capital spending", "PH26_PRES / PH26_CALL", "Pres p.13; Call N/A", "Medium", "Management outlook; no independent company-specific forecast."],
  ["Parker-Hannifin", "Transportation", "~14% of FY2026 sales", "Medium", "Heavy-duty truck orders strong; automotive challenged", "+MSD FY2027", "Strong HD truck orders; customers increasing build rates; automotive demand challenged by interest rates and affordability", "Truck build rates versus auto affordability", "PH26_PRES", "p.13", "High", "Exposure percentage explicitly disclosed."],
  ["Parker-Hannifin", "Off-Highway", "~13% of FY2026 sales", "Medium", "Construction/mining improved; agriculture remained soft", "+MSD FY2027", "Gradual acceleration in Construction driven by infrastructure spend; softness continues in Ag", "Infrastructure spending and farm economics", "PH26_PRES / PH26_CALL", "Pres p.13; Call N/A", "High", "Exposure percentage explicitly disclosed."],
  ["Parker-Hannifin", "Energy", "~7% of FY2026 sales", "Medium", "Power generation strong; oil and gas softer", "+MSD FY2027", "Strong Power Gen growth; Oil & Gas growth expected flat", "Electricity demand and gas-turbine activity", "PH26_PRES", "p.13", "High", "Exposure percentage explicitly disclosed."],
  ["Parker-Hannifin", "HVAC / Refrigeration", "~4% of FY2026 sales", "Low", "Commercial HVAC growing; residential inventories normalizing", "+MSD FY2027", "Commercial HVAC growth driven by infrastructure spending; residential HVAC improving", "Infrastructure and channel inventory normalization", "PH26_PRES", "p.13", "High", "Exposure percentage explicitly disclosed."],
  ["Parker-Hannifin", "Data Centers", "~1.5% of sales", "Low", "Grew nicely with good orders", "Strong growth expected", "Good exposure in hoses, couplings, manifolds, fittings, and thermal-management materials", "Liquid cooling and interconnected technologies", "PH26_CALL", "N/A (HTML)", "Medium", "Management said prior disclosure was 1%; exposure remains too small for a formal vertical."],
  ["Parker-Hannifin", "Semiconductor / Electronics", "N/A", "Medium (qualitative)", "Electronics drove strong international orders; APAC Q4 organic growth 15.9%", "Strong area expected to remain", "Electronics and in-plant drove international order strength", "APAC electronics demand", "PH26_CALL / PH26_PRES", "Call N/A; Pres p.21", "Medium", "No exposure percentage or country split disclosed."],
  ["Eaton", "Data Centers", "N/A", "High", "CEO called data centers a key growth driver; Boyd Thermal contributed to Electrical Global", "Included within raised 11%-13% FY2026 organic guide", "Robust demand across end markets", "Power distribution, thermal systems, switchgear and modular enclosures", "ETN26Q2_ER", "N/A (HTML)", "High", "No revenue-exposure percentage disclosed in the supplied release."],
  ["Eaton", "Electrical Infrastructure", "N/A", "High", "Electrical Americas organic +18%; Electrical Global organic +18%; strong orders/backlog", "11%-13% FY2026 company organic growth", "Broad end-market strength", "Electrification, utilities, power management, data centers", "ETN26Q2_ER", "N/A (HTML)", "High", "Segment mix differs materially from Parker."],
  ["Eaton", "Aerospace", "$1.2bn Q2 sales", "Medium", "Q2 sales +13%; organic +7%; backlog +28%", "Company-level guide only", "Broad end-market strength", "Aircraft electrical and power-management demand", "ETN26Q2_ER", "N/A (HTML)", "High", "Quarterly dollars, not annual exposure percentage."],
  ["Eaton", "Transportation / Mobility", "$841m Q2 sales", "Low", "Organic sales -2%; margin improved", "Mobility separation expected Q1 2027", "Portfolio transformation toward Electrical and Aerospace", "On-road/off-road OEM and aftermarket", "ETN26Q2_ER", "N/A (HTML)", "High", "Quarterly dollars, not exposure percentage."],
  ["Honeywell Aerospace", "Commercial Aftermarket", "$2.026bn Q2 sales", "High", "Sales +8% with broad installed-base demand", "Company FY2026 organic guide revised to 4%-5%", "Higher business-aviation flight hours supported growth", "Installed base, flight hours and retrofit/modification/upgrade wins", "HONA26Q2_ER", "N/A (HTML)", "High", "Pure-play aerospace; quarterly dollars."],
  ["Honeywell Aerospace", "Commercial Original Equipment", "$679m Q2 sales", "Medium", "Sales +6% as shipments recoupled to build schedules", "Supply capabilities constrained full-year outlook", "Customer build schedules increased", "OEM build rates and supply availability", "HONA26Q2_ER", "N/A (HTML)", "High", "Quarterly dollars."],
  ["Honeywell Aerospace", "Defense & Space", "$1.817bn Q2 sales", "High", "Sales +3%; orders led by Defense and Space", "Secular trends strong, but supply constraints limit output", "Domestic volume offset international constraints/program wind-down", "Defense budgets, program demand, supply chain", "HONA26Q2_ER", "N/A (HTML)", "High", "Quarterly dollars."],
  ["Moog", "Aerospace & Defense", "$336m Space & Defense; $245m Military Aircraft; $254m Commercial Aircraft (Q3, rounded)", "High", "Space & Defense +17%; Military Aircraft +9%; Commercial Aircraft +17%", "FY2026 sales guidance $4.4bn; no organic guide", "Broad defense, aftermarket, production-program strength", "Missiles, space vehicles, aircraft programs and aftermarket", "MOG26Q3_ER", "pp.2,7", "High", "Source-native segment figures shown separately; no combined exposure percentage is inferred."],
  ["Moog", "Industrial", "$282m Q3 sales", "Medium", "Sales +18%", "FY2026 company sales guidance $4.4bn", "Strong demand for data-center cooling pumps, medical devices and energy products", "Data-center cooling, medical and energy", "MOG26Q3_ER", "p.2", "High", "Quarterly dollars."],
  ["Moog", "Data Centers", "N/A", "Medium (qualitative)", "Growing cooling-pump business supported Industrial sales and margin", "No separate guidance", "Strong demand for data-center cooling pumps", "Liquid cooling", "MOG26Q3_ER", "p.2", "Medium", "No stand-alone exposure percentage disclosed."],
];
{
  const s = sheets["6 End Markets"];
  writeTitle(s, "Deliverable 6 - Cross-Company End-Market Exposure Matrix", "Exposure labels are qualitative unless a percentage is explicitly disclosed. Quarterly sales dollars are not converted into annual exposure percentages.", "L");
  const headers = ["Company", "End market", "Approx. revenue exposure", "Exposure class", "Current trend", "Forward outlook", "Management wording", "Important drivers", "Source", "Page", "Confidence", "Notes / definition caveat"];
  writeHeader(s, 4, headers);
  const end = writeRows(s, 5, endMarketRows);
  wrapColumns(s, ["A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "L"], 5, end);
  s.getRange(`D5:D${end}`).conditionalFormats.add("containsText", { text: "High", format: { fill: palette.paleGreen, font: { color: palette.green, bold: true } } });
  s.getRange(`D5:D${end}`).conditionalFormats.add("containsText", { text: "Medium", format: { fill: palette.paleGold, font: { color: palette.navy, bold: true } } });
  s.getRange(`D5:D${end}`).conditionalFormats.add("containsText", { text: "Low", format: { fill: palette.lightGray, font: { color: palette.gray, bold: true } } });
  setWidths(s, [24, 30, 26, 20, 52, 30, 64, 44, 24, 18, 14, 60]);
  s.freezePanes.freezeRows(4);
  styleBase(s);
}

// -------------------- GAAP vs Adjusted --------------------
{
  const s = sheets["7 GAAP vs Adjusted"];
  writeTitle(s, "Deliverable 7 - Parker GAAP vs. Adjusted", "EPS and margin gaps are formula-derived from source-linked values. Adjustment categories remain visible; adjusted results are not treated as automatically superior.", "I");
  writeHeader(s, 4, ["Fiscal year", "GAAP EPS", "Adjusted EPS", "EPS gap", "Adjusted premium (%)", "Reported segment margin (%)", "Adjusted segment margin (%)", "Margin gap (bps)", "Interpretation"]);
  const years = [
    ["FY2024", "FY2024 ended 2024-06-30", "PH24_ER pp.5,7"],
    ["FY2025", "FY2025 ended 2025-06-30", "PH25_ER pp.5-6"],
    ["FY2026", "FY2026 ended 2026-06-30", "PH26_ER pp.6-7"],
  ];
  const rows = years.map((y) => [y[0], null, null, null, null, null, null, null, y[2]]);
  writeRows(s, 5, rows);
  s.getRange("B5:B7").formulas = years.map((y) => [masterFormula({ company: "Parker-Hannifin", fiscal: y[1], grain: "Full Year", metric: "Diluted EPS", segment: "Total Company" })]);
  s.getRange("C5:C7").formulas = years.map((y) => [masterFormula({ company: "Parker-Hannifin", fiscal: y[1], grain: "Full Year", metric: "Adjusted diluted EPS", segment: "Total Company" })]);
  s.getRange("D5:D7").formulas = [["=C5-B5"], ["=C6-B6"], ["=C7-B7"]];
  s.getRange("E5:E7").formulas = [["=IF(B5=0,\"N/A\",C5/B5-1)"], ["=IF(B6=0,\"N/A\",C6/B6-1)"], ["=IF(B7=0,\"N/A\",C7/B7-1)"]];
  s.getRange("F5:F7").formulas = years.map((y) => [masterFormula({ company: "Parker-Hannifin", fiscal: y[1], grain: "Full Year", metric: "Segment operating margin", segment: "Total Company" })]);
  s.getRange("G5:G7").formulas = years.map((y) => [masterFormula({ company: "Parker-Hannifin", fiscal: y[1], grain: "Full Year", metric: "Adjusted segment operating margin", segment: "Total Company" })]);
  s.getRange("H5:H7").formulas = [["=(G5-F5)*100"], ["=(G6-F6)*100"], ["=(G7-F7)*100"]];
  s.getRange("B5:D7").format.numberFormat = "$0.00;[Red]($0.00);-";
  s.getRange("E5:E7").format.numberFormat = "0.0%";
  s.getRange("F5:G7").format.numberFormat = "0.0";
  s.getRange("H5:H7").format.numberFormat = "0";
  s.getRange("I5").values = [["EPS gap was wide in FY2024; the FY2025 gap nearly disappeared because divestiture gains and discrete tax benefits offset recurring add-backs; FY2026 widened again. The margin gap narrowed from 340 bps to 280 bps."]];
  s.getRange("I6").values = [["FY2025 is not evidence that recurring acquired-intangible amortization vanished; it was offset by gains and tax benefits."]];
  s.getRange("I7").values = [["FY2026 adjusted EPS excludes amortization, realignment/integration/acquisition costs, and impairment/pension items, but also removes tariff and insurance gains."]];
  s.getRange("I5:I7").format.wrapText = true;

  writeSection(s, 9, "Major adjustment categories", "I");
  writeHeader(s, 10, ["Fiscal year", "Adjustment", "Amount (USDm)", "EPS impact", "Classification", "Direction", "Source", "Page", "Audit note"]);
  const detailRows = adjustmentData.map((d) => [d[0].slice(0, 6), d[1], d[2], d[3], d[4], d[2] < 0 ? "Gain / reduction" : "Expense / add-back", d[5], d[6], d[1] === "Acquired intangible asset amortization" || d[1] === "Amortization of acquired intangibles" ? "Recurring accounting adjustment across all three years." : "Source-reconciled item; review recurrence before relying on adjusted results."]);
  const end = writeRows(s, 11, detailRows);
  s.getRange(`C11:D${end}`).format.numberFormat = "#,##0.00;[Red](#,##0.00);-";
  wrapColumns(s, ["A", "B", "E", "F", "G", "I"], 11, end);
  setWidths(s, [14, 40, 18, 16, 32, 20, 16, 10, 62]);
  s.freezePanes.freezeRows(4);
  styleBase(s);
}

// -------------------- Guidance Accuracy --------------------
{
  const s = sheets["8 Guidance Accuracy"];
  writeTitle(s, "Deliverable 8 - Parker Guidance vs. Actual", "Initial guidance is compared with the final annual result. Final/revised guidance is N/A because interim FY2025 and FY2026 releases were not supplied.", "K");
  const headers = ["Fiscal year", "Metric", "Initial low", "Initial midpoint", "Initial high", "Final guidance", "Actual", "Beat / Miss / Within", "Basis", "Initial source", "Actual source"];
  writeHeader(s, 4, headers);
  const guideRows = [
    ["FY2025", "Reported sales growth", "FY2025 initial guidance issued 2024-08-08", "FY2025 ended 2025-06-30", "%", "Reported", "PH24_ER p.1", "PH25_ER p.5"],
    ["FY2025", "Organic sales growth", "FY2025 initial guidance issued 2024-08-08", "FY2025 ended 2025-06-30", "%", "Adjusted (non-GAAP)", "PH24_ER p.1", "PH25_ER p.5"],
    ["FY2025", "Segment operating margin", "FY2025 initial guidance issued 2024-08-08", "FY2025 ended 2025-06-30", "%", "Reported", "PH24_ER p.10", "PH25_ER p.5"],
    ["FY2025", "Adjusted segment operating margin", "FY2025 initial guidance issued 2024-08-08", "FY2025 ended 2025-06-30", "%", "Adjusted (non-GAAP)", "PH24_ER p.10", "PH25_ER p.5"],
    ["FY2025", "Diluted EPS", "FY2025 initial guidance issued 2024-08-08", "FY2025 ended 2025-06-30", "USD/share", "Reported (GAAP)", "PH24_ER p.10", "PH25_ER p.6"],
    ["FY2025", "Adjusted diluted EPS", "FY2025 initial guidance issued 2024-08-08", "FY2025 ended 2025-06-30", "USD/share", "Adjusted (non-GAAP)", "PH24_ER p.10", "PH25_ER p.6"],
    ["FY2026", "Reported sales growth", "FY2026 initial guidance issued 2025-08-07", "FY2026 ended 2026-06-30", "%", "Reported", "PH25_ER p.1", "PH26_ER p.6"],
    ["FY2026", "Organic sales growth", "FY2026 initial guidance issued 2025-08-07", "FY2026 ended 2026-06-30", "%", "Adjusted (non-GAAP)", "PH25_ER p.9", "PH26_ER p.6"],
    ["FY2026", "Segment operating margin", "FY2026 initial guidance issued 2025-08-07", "FY2026 ended 2026-06-30", "%", "Reported", "PH25_ER p.9", "PH26_ER p.6"],
    ["FY2026", "Adjusted segment operating margin", "FY2026 initial guidance issued 2025-08-07", "FY2026 ended 2026-06-30", "%", "Adjusted (non-GAAP)", "PH25_ER p.9", "PH26_ER p.6"],
    ["FY2026", "Diluted EPS", "FY2026 initial guidance issued 2025-08-07", "FY2026 ended 2026-06-30", "USD/share", "Reported (GAAP)", "PH25_ER p.9", "PH26_ER p.7"],
    ["FY2026", "Adjusted diluted EPS", "FY2026 initial guidance issued 2025-08-07", "FY2026 ended 2026-06-30", "USD/share", "Adjusted (non-GAAP)", "PH25_ER p.9", "PH26_ER p.7"],
  ];
  const values = guideRows.map((r) => [r[0], r[1], null, null, null, "N/A - interim release not supplied", null, null, r[5], r[6], r[7]]);
  const end = writeRows(s, 5, values);
  const lowFormulas = guideRows.map((r) => [masterFormula({ company: "Parker-Hannifin", fiscal: r[2], grain: "Forward Full Year", metric: `${r[1]} guidance - low` })]);
  const midFormulas = guideRows.map((r) => [masterFormula({ company: "Parker-Hannifin", fiscal: r[2], grain: "Forward Full Year", metric: `${r[1]} guidance - midpoint` })]);
  const highFormulas = guideRows.map((r) => [masterFormula({ company: "Parker-Hannifin", fiscal: r[2], grain: "Forward Full Year", metric: `${r[1]} guidance - high` })]);
  const actualFormulas = guideRows.map((r) => [masterFormula({ company: "Parker-Hannifin", fiscal: r[3], grain: "Full Year", metric: r[1], segment: "Total Company" })]);
  s.getRange(`C5:C${end}`).formulas = lowFormulas;
  s.getRange(`D5:D${end}`).formulas = midFormulas;
  s.getRange(`E5:E${end}`).formulas = highFormulas;
  s.getRange(`G5:G${end}`).formulas = actualFormulas;
  const statusFormulas = guideRows.map((rowData, idx) => {
    const row = 5 + idx;
    if (rowData[0] === "FY2026" && rowData[1] === "Organic sales growth") {
      return [`=IF(G${row}>D${row},\"Above midpoint\",IF(G${row}<D${row},\"Below midpoint\",\"At midpoint\"))`];
    }
    return [`=IF(G${row}<C${row},\"Miss\",IF(G${row}>E${row},\"Beat\",\"Within range\"))`];
  });
  s.getRange(`H5:H${end}`).formulas = statusFormulas;
  s.getRange(`C5:G${end}`).format.numberFormat = "0.00;[Red](0.00);-";
  s.getRange(`H5:H${end}`).conditionalFormats.add("containsText", { text: "Beat", format: { fill: palette.paleGreen, font: { color: palette.green, bold: true } } });
  s.getRange(`H5:H${end}`).conditionalFormats.add("containsText", { text: "Miss", format: { fill: palette.paleRed, font: { color: palette.red, bold: true } } });
  s.getRange(`H5:H${end}`).conditionalFormats.add("containsText", { text: "Within", format: { fill: palette.paleGold, font: { color: palette.navy, bold: true } } });
  s.getRange(`H5:H${end}`).conditionalFormats.add("containsText", { text: "Above midpoint", format: { fill: palette.paleGreen, font: { color: palette.green, bold: true } } });
  s.getRange(`H5:H${end}`).conditionalFormats.add("containsText", { text: "Below midpoint", format: { fill: palette.paleRed, font: { color: palette.red, bold: true } } });
  s.getRange(`H5:H${end}`).conditionalFormats.add("containsText", { text: "At midpoint", format: { fill: palette.paleGold, font: { color: palette.navy, bold: true } } });
  wrapColumns(s, ["A", "B", "F", "H", "I", "J", "K"], 5, end);
  setWidths(s, [14, 38, 15, 17, 15, 34, 15, 22, 26, 24, 24]);
  writeSection(s, end + 2, "Observed management tendency", "K");
  s.getRange(`A${end + 3}:K${end + 5}`).merge();
  s.getRange(`A${end + 3}`).values = [["Profit and margin guidance was conservative in both observed years: actual reported/adjusted margins and EPS finished above the initial ranges. Growth guidance was mixed: FY2025 reported and organic growth missed their initial ranges; FY2026 reported growth beat its initial range, and organic growth finished above the approximately 3% midpoint assumption Parker disclosed without a range. With only two initial-to-actual observations and no supplied interim guidance history, the defensible assessment is: conservative on profitability, mixed on growth, and insufficient evidence to label overall forecasting behavior as consistently conservative or aggressive."]];
  s.getRange(`A${end + 3}:K${end + 5}`).format = { fill: palette.paleGold, font: { color: palette.navy, italic: true }, wrapText: true, borders: { preset: "outside", style: "thin", color: palette.gold } };
  s.freezePanes.freezeRows(4);
  styleBase(s);
}

// ---------------- Management vs External Research ----------------
const bullRows = [
  ["Aerospace backlog and aftermarket", "PwC reports nearly 15,000 commercial aircraft in backlog and expects aftermarket growth to outpace OEM output in 2026.", "PWC_AD26", "pp.21,24,39", "Supports Parker's aerospace and aftermarket exposure."],
  ["Defense demand", "PwC reports defense backlog up 14% in 2025 and more than 50% over three years, with production still below demand.", "PWC_AD26", "pp.27,32", "Supports long-cycle defense demand while emphasizing execution."],
  ["Automation and smart manufacturing", "Deloitte finds 80% of surveyed manufacturers plan to spend at least 20% of improvement budgets on smart manufacturing, including automation, sensors, analytics and cloud.", "DELOITTE_MFG26", "p.3", "Supports Parker's in-plant/automation opportunity."],
  ["Data centers and semiconductors", "Deloitte expects data-center and semiconductor investment to drive manufacturing demand; UOB links reindustrialization to power, grid and automation demand.", "DELOITTE_MFG26 / UOB_2H26", "Deloitte p.6; UOB p.10", "Supports electrical, thermal-management, power-generation and automation demand."],
];
const bearRows = [
  ["Aerospace demand slowdown", "McKinsey/Aviation Week reports 77% of respondents expect below-baseline growth over the next two to three years.", "MCK_AW26", "p.4", "Backlog can delay the impact, but it does not remove end-demand risk."],
  ["Aftermarket retirement cliff", "About 3,000 aircraft are overdue to retire; airlines ranked parking/retiring aircraft as their first slowdown response, threatening high-margin legacy aftermarket demand.", "MCK_AW26", "pp.5-6", "Direct risk to extrapolating current aftermarket margins indefinitely."],
  ["Supply-chain and labor constraints", "PwC expects supply chains and workforce stability to remain major constraints; labor costs and program charges can pressure margins.", "PWC_AD26", "p.32", "Demand can remain strong while revenue and margin conversion disappoint."],
  ["Reindustrialization execution", "UOB highlights financing constraints, labor shortages, permitting delays and transformer/grid-component bottlenecks.", "UOB_2H26", "p.10", "Industrial demand is structurally favorable but the path is unlikely to be linear."],
];
const disagreementRows = [
  ["Commercial aerospace growth durability", "Parker expects high-single-digit Aerospace & Defense growth in FY2027 and high-single-digit aerospace growth through FY2031.", "McKinsey/Aviation Week expects slower growth ahead; 77% of respondents expect below-baseline growth over two to three years.", "PH26_PRES p.13; PH26_CALL N/A; MCK_AW26 p.4", "Material", "Company-specific backlog supports Parker near term, but sector demand may normalize later."],
  ["Aftermarket durability", "Management expects sustained commercial aftermarket growth because older aircraft remain in service and shop visits/restocking continue.", "McKinsey/Aviation Week warns the same aging fleet can create a retirement cliff if airline economics weaken.", "PH26_CALL N/A; MCK_AW26 pp.5-6", "Material", "Same installed-base fact supports opposite scenarios; monitor retirements and platform mix."],
  ["Industrial recovery", "Management calls the recovery broadening and says FY2027 North America organic growth is volume-led.", "Deloitte describes 2025 manufacturing contraction and recommends planning for continuation, contraction, or renewed growth rather than one base case.", "PH26_CALL N/A; DELOITTE_MFG26 p.1", "Moderate", "Parker order data are stronger than the broad macro base, but recovery breadth needs confirmation."],
  ["Capacity and execution", "Management believes about 2.5% of sales in CapEx plus continuous improvement is sufficient for planned growth.", "PwC and UOB emphasize supply-chain coordination, labor, permitting and equipment bottlenecks as persistent limits on converting demand to output.", "PH26_CALL N/A; PWC_AD26 p.32; UOB_2H26 p.10", "Moderate", "Parker may outperform the sector, but external constraints remain an execution risk."],
];
{
  const s = sheets["9 Mgmt vs External"];
  writeTitle(s, "Deliverable 9 - Management vs. External Industry Research", "The supplied third-party reports are industry research, not Parker-specific analyst coverage. Company facts and external views remain separate.", "F");
  writeSection(s, 4, "Bull case themes in external research", "F");
  writeHeader(s, 5, ["Theme", "External research view", "Source", "Page", "Relevance to Parker", "Fact / opinion boundary"]);
  let end = writeRows(s, 6, bullRows.map((r) => [...r, "Third-party industry evidence; not Parker guidance."]));
  wrapColumns(s, ["A", "B", "C", "D", "E", "F"], 6, end);
  const bearSection = end + 2;
  writeSection(s, bearSection, "Bear case themes in external research", "F");
  writeHeader(s, bearSection + 1, ["Theme", "External research view", "Source", "Page", "Relevance to Parker", "Fact / opinion boundary"]);
  end = writeRows(s, bearSection + 2, bearRows.map((r) => [...r, "Third-party industry risk; not a Parker forecast."]));
  wrapColumns(s, ["A", "B", "C", "D", "E", "F"], bearSection + 2, end);
  const disagreeSection = end + 2;
  writeSection(s, disagreeSection, "Management vs. external disagreement / tension", "F");
  writeHeader(s, disagreeSection + 1, ["Topic", "Management view", "External research view", "Evidence", "Degree", "Analytical implication"]);
  const dStart = disagreeSection + 2;
  const dEnd = writeRows(s, dStart, disagreementRows);
  wrapColumns(s, ["A", "B", "C", "D", "F"], dStart, dEnd);
  s.getRange(`E${dStart}:E${dEnd}`).conditionalFormats.add("containsText", { text: "Material", format: { fill: palette.paleRed, font: { color: palette.red, bold: true } } });
  s.getRange(`E${dStart}:E${dEnd}`).conditionalFormats.add("containsText", { text: "Moderate", format: { fill: palette.paleGold, font: { color: palette.navy, bold: true } } });
  setWidths(s, [34, 82, 82, 42, 16, 64]);
  s.freezePanes.freezeRows(5);
  styleBase(s);
}

// ------------------------ Chart Specs ------------------------
const chartSpecs = [
  [1, "Parker Sales Growth vs. Organic Growth, FY2024-FY2026", "How much of reported growth came from underlying business performance?", "Fiscal year", "Growth (%)", "Reported sales growth; Organic sales growth", "Master rows for FY2024-FY2026 total-company growth", "FY2026 acceleration was primarily organic, while FX/acquisitions/divestitures explain the residual.", "Keep", "Clustered columns or two-line chart; zero baseline; label exact values."],
  [2, "Parker Segment Organic Growth, FY2024-FY2026", "Which segments drove growth?", "Fiscal year", "Organic sales growth (%)", "North America; International; Aerospace", "Annual segment organic-growth rows", "Aerospace remained the consistent growth engine; Industrial segments turned positive in FY2026.", "Keep", "Clustered columns; consistent scale across segments."],
  [3, "Parker Adjusted Segment Operating Margin, FY2024-FY2026", "Where did profitability improve?", "Fiscal year", "Adjusted segment operating margin (%)", "North America; International; Aerospace", "Annual adjusted segment-margin rows", "All three segments expanded; Aerospace remained highest while International improved fastest in FY2026.", "Keep", "Three lines; do not mix reported and adjusted margins."],
  [4, "Peer Organic Growth vs. Operating Margin", "Which peers combine growth and profitability?", "Organic growth (%)", "Operating/segment margin (%)", "One point per company", "Comparable organic growth and margin rate for the same period and definition", "Current files support only Parker and Eaton with both disclosed rates; Honeywell lacks a margin rate and Moog lacks organic growth.", "Drop with current files", "Do not create a two-point scatter. Revive only after obtaining comparable peer disclosures."],
  [5, "Industrial End-Market Exposure and Outlook", "Where are companies exposed and what is the current direction?", "End market", "Qualitative exposure / outlook", "Companies as rows; end markets as columns", "End Markets sheet classifications and disclosed percentages", "Parker is balanced across aerospace and industrial verticals; Eaton is concentrated in electrical/data-center demand; Honeywell and Moog skew aerospace/defense.", "Keep", "Heatmap-style table, not a conventional chart; retain N/A and source notes."],
  [6, "Parker Initial Guidance vs. Actual", "Does management guide conservatively or aggressively?", "Fiscal year and metric", "Guidance range and actual", "Organic growth; adjusted segment margin; adjusted EPS", "Guidance Accuracy sheet FY2025-FY2026", "Profit/margin guidance was conservative in both observed years; growth was mixed in FY2025 and strong in FY2026.", "Keep with caveat", "Range bars plus actual dots; note missing revised/final guidance and two-year sample."],
];
{
  const s = sheets["10 Chart Specs"];
  writeTitle(s, "Deliverable 10 - Recommended Chart Specifications", "No charts have been created. One requested peer scatter is explicitly dropped because the supplied data do not support a meaningful comparable plot.", "I");
  writeHeader(s, 4, ["#", "Title", "Analytical question", "X-axis", "Y-axis", "Series", "Data required", "Expected takeaway", "Status / design note"]);
  const rows = chartSpecs.map((r) => [r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], `${r[8]} - ${r[9]}`]);
  const end = writeRows(s, 5, rows);
  wrapColumns(s, ["B", "C", "D", "E", "F", "G", "H", "I"], 5, end);
  s.getRange(`I5:I${end}`).conditionalFormats.add("containsText", { text: "Keep", format: { fill: palette.paleGreen, font: { color: palette.green, bold: true } } });
  s.getRange(`I5:I${end}`).conditionalFormats.add("containsText", { text: "Drop", format: { fill: palette.paleRed, font: { color: palette.red, bold: true } } });
  setWidths(s, [8, 52, 58, 28, 32, 44, 58, 66, 68]);
  s.freezePanes.freezeRows(4);
  styleBase(s);
}

// ------------------------ Article Outline ------------------------
const outlineRows = [
  ["Working title", "How to Read an Industrial Company's Earnings Report", "Frame the piece as a repeatable operating-analysis sequence, with Parker as the case study.", "Define scope: growth quality, profit conversion, end markets and credibility; exclude valuation.", "Keep the opening procedural, not personal."],
  ["1. Is the company growing?", "Start with total sales, then organic growth and segment growth.", "Parker FY2024-FY2026 total/organic growth and the three segment growth series.", "A higher reported rate can come from acquisitions or FX; annual and quarterly data must not be mixed.", "Why it matters: total growth alone does not reveal the operating engine."],
  ["2. Is the growth real?", "Decompose reported growth into organic, acquisitions, FX and divestitures; use evidence rather than invented price/volume splits.", "FY2026 bridge: 8.3% reported, 6.6% organic, +1.2 acquisitions, +1.2 FX, -0.7 divestitures; evidence matrix for aerospace, APAC electronics, data centers and power generation.", "Price and volume are N/A for full-year FY2026; management's FY2027 North America 'all volume' comment is forward-looking, not a FY2026 decomposition.", "Why it matters: distinguish durable demand from accounting/portfolio effects."],
  ["3. Is growth turning into profit?", "Compare reported and adjusted segment margin, incremental conversion, EPS and cash flow.", "Parker margins rose to 24.5% reported / 27.3% adjusted; FCF reached $3.905bn, 18.2% margin and 107% conversion.", "Review recurring acquired-intangible amortization and one-time gains; FY2025 adjusted gap was unusually small because gains/tax benefits offset add-backs.", "Why it matters: sales growth is only valuable operationally when it converts into margin and cash."],
  ["4. Where will future growth come from?", "Read segment orders/backlog, end-market outlook and guidance together.", "Aerospace backlog/orders; Industrial recovery; FY2027 HSD A&D and MSD industrial verticals; data-center exposure around 1.5%.", "Backlog is visibility, not guaranteed revenue; peer periods and order definitions differ.", "Why it matters: diversified industrial companies contain different cycles under one ticker."],
  ["5. Is management credible?", "Compare initial ranges with actual outcomes and pressure-test management views against external research.", "FY2025/FY2026 guidance table; PwC bullish backlog/capacity view; McKinsey retirement-cliff risk; Deloitte/UOB industrial tailwinds and bottlenecks.", "Only two complete initial-to-actual observations; revised guidance history is missing.", "Why it matters: credibility is metric-specific, not a single label."],
  ["First-pass reading order", "1) headline growth; 2) organic bridge; 3) segment margin; 4) cash flow; 5) guidance; 6) end-market/order commentary; 7) reconciliation.", "Use the workbook's trend, segment, guidance and GAAP/adjusted sheets.", "Do not begin with every footnote, but flag questions for the second pass.", "A compact checklist makes the article usable like technical documentation."],
  ["What to defer to deep diligence", "Detailed accounting footnotes, pensions, tax footnotes, full balance sheet, every cash-flow line, legal disclosures and boilerplate risk language.", "FY2026 10-K is unavailable, so these areas cannot yet be completed.", "Important for deep diligence, but not necessary for first-pass operating analysis.", "Do not imply these items are unimportant."],
  ["Conclusion", "Summarize the method, not an investment verdict.", "Parker demonstrates strong FY2026 organic growth, margin expansion and cash conversion alongside aerospace concentration and execution risks.", "No valuation, target price, buy/sell language or claim that one peer is 'better' from one metric.", "End with a reusable checklist and the remaining data gaps."],
];
{
  const s = sheets["11 Article Outline"];
  writeTitle(s, "Deliverable 11 - Short Article Outline", "Outline only. The full article is intentionally not written until the dataset and analysis are accepted.", "E");
  writeHeader(s, 4, ["Section", "Core instruction", "Parker / peer evidence", "Caveat / what to ignore on first pass", "Why this matters"]);
  const end = writeRows(s, 5, outlineRows);
  wrapColumns(s, ["A", "B", "C", "D", "E"], 5, end);
  setWidths(s, [34, 74, 78, 72, 58]);
  s.freezePanes.freezeRows(4);
  styleBase(s);
}

// ---------------------------- Checks ----------------------------
{
  const s = sheets.Checks;
  writeTitle(s, "Audit Checks and Validation Status", "Control sheet for completeness, formulas, units, period alignment, and known limitations.", "F");
  writeHeader(s, 4, ["Check", "Formula / method", "Result", "Status", "Impact", "Required caveat / action"]);
  const checks = [
    ["Source inventory row count", "Count supplied documents plus explicit FY2026 10-K gap", sourceInventory.length, sourceInventory.length === 13 ? "PASS" : "FAIL", "High", "Expected 12 available documents plus one unavailable 10-K record."],
    ["Master dataset row count", "Count normalized metric rows", masterRows.length, masterRows.length > 200 ? "PASS" : "FAIL", "High", "Dataset should cover Parker history, segments, guidance, peers and external research."],
    ["Parker annual periods", "FY2024, FY2025, FY2026 present", 3, "PASS", "High", "All three fiscal years are annual and end June 30."],
    ["Parker segment-year rows", "3 segments x 3 years", segmentData.length, segmentData.length === 9 ? "PASS" : "FAIL", "High", "No quarterly values inserted into the annual segment table."],
    ["Peer period comparability", "Manual period/grain review", "Different quarter/full-year bases", "CAVEAT", "High", "Do not rank annual Parker against peer quarters without an explicit period caveat."],
    ["Reported vs adjusted separation", "Metric basis reviewed in Master column J", "Separated", "PASS", "High", "Peer definitions still differ; see each row's Basis and Notes."],
    ["HTML pagination", "Manual source-type review", "N/A (HTML)", "CAVEAT", "Medium", "No page numbers were invented for HTML releases or transcript."],
    ["FY2026 10-K availability", "Source inventory status", "Unavailable", "CAVEAT", "High", "Footnote-level diligence is incomplete until the filing is added."],
    ["Guidance revisions", "Interim releases checked in supplied set", "Not supplied", "CAVEAT", "High", "Initial-to-actual accuracy is usable; frequency of revisions cannot be assessed."],
    ["Peer scatter chart", "Comparable x/y disclosure review", "Only Parker and Eaton disclose both rates", "PASS - DROP", "Medium", "Do not create a two-point scatter; obtain comparable organic growth and margin rates first."],
    ["Country-level International data", "Regional supplements reviewed", "Not disclosed", "PASS - N/A", "Medium", "Use EMEA/APAC/Latin America only; do not infer country trends."],
    ["Price / volume decomposition", "Full-year releases and call reviewed", "Not disclosed numerically", "PASS - N/A", "Medium", "Keep FY2027 qualitative volume/pricing comments separate from FY2026 actuals."],
  ];
  const end = writeRows(s, 5, checks);
  wrapColumns(s, ["A", "B", "C", "E", "F"], 5, end);
  s.getRange(`D5:D${end}`).conditionalFormats.add("containsText", { text: "PASS", format: { fill: palette.paleGreen, font: { color: palette.green, bold: true } } });
  s.getRange(`D5:D${end}`).conditionalFormats.add("containsText", { text: "CAVEAT", format: { fill: palette.paleGold, font: { color: palette.navy, bold: true } } });
  s.getRange(`D5:D${end}`).conditionalFormats.add("containsText", { text: "FAIL", format: { fill: palette.paleRed, font: { color: palette.red, bold: true } } });
  setWidths(s, [36, 52, 30, 18, 14, 76]);
  writeSection(s, end + 2, "Overall validation assessment", "F");
  s.getRange(`A${end + 3}:F${end + 5}`).merge();
  s.getRange(`A${end + 3}`).values = [["SHARE WITH CAVEATS - The workbook is internally consistent for first-pass operating analysis and every major number is source/page tagged or explicitly marked N/A. The material limitations are the missing FY2026 10-K, non-comparable peer periods/definitions, absent interim guidance releases, and lack of Parker-specific external analyst research."]];
  s.getRange(`A${end + 3}:F${end + 5}`).format = { fill: palette.paleGold, font: { bold: true, color: palette.navy }, wrapText: true, borders: { preset: "outside", style: "medium", color: palette.gold } };
  s.freezePanes.freezeRows(4);
  styleBase(s);
}

// Workbook-wide polish.
for (const name of sheetNames) {
  const s = sheets[name];
  const used = s.getUsedRange();
  if (used) {
    used.format.verticalAlignment = "top";
  }
}

// Compact structural inspection before rendering/export.
const workbookSummary = await workbook.inspect({
  kind: "workbook,sheet",
  include: "id,name",
  maxChars: 8000,
});
console.log(workbookSummary.ndjson ?? workbookSummary);

// Render every sheet for visual QA. Tall data sheets are rendered at a smaller scale.
for (const name of sheetNames) {
  const preview = await workbook.render({
    sheetName: name,
    autoCrop: "all",
    scale: name === "2 Master Dataset" ? 0.45 : 0.7,
    format: "png",
  });
  const safeName = name.replace(/[^A-Za-z0-9]+/g, "_").replace(/^_|_$/g, "");
  await fs.writeFile(
    path.join(previewDir, `${safeName}.png`),
    new Uint8Array(await preview.arrayBuffer()),
  );
}

const xlsx = await SpreadsheetFile.exportXlsx(workbook);
await xlsx.save(outputPath);

console.log(JSON.stringify({
  outputPath,
  previewDir,
  sheets: sheetNames.length,
  sourceRows: sourceInventory.length,
  masterRows: masterRows.length,
  masterStartRow,
  masterEndRow,
}, null, 2));
