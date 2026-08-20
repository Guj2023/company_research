import fs from "node:fs/promises";
import path from "node:path";
import sharp from "sharp";

const outputDir = path.resolve(
  process.argv[2] ?? path.join(process.cwd(), "outputs", "parker-example", "article_assets"),
);
await fs.mkdir(outputDir, { recursive: true });

const W = 1600;
const H = 900;
const plot = { x: 135, y: 235, w: 1330, h: 500 };
const colors = {
  ink: "#172033",
  muted: "#667085",
  grid: "#D9DEE8",
  blue: "#2563EB",
  blueLight: "#AFC9FA",
  orange: "#EA580C",
  orangeLight: "#FED7AA",
  gold: "#C58A10",
  grey: "#98A2B3",
  greyLight: "#D0D5DD",
};

const esc = (s) => String(s).replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;");

function text(x, y, value, { size = 24, weight = 400, fill = colors.ink, anchor = "start", family = "Arial, Helvetica, sans-serif" } = {}) {
  return `<text x="${x}" y="${y}" font-family="${family}" font-size="${size}" font-weight="${weight}" fill="${fill}" text-anchor="${anchor}">${esc(value)}</text>`;
}

function multilineText(x, y, lines, options = {}) {
  const lineHeight = options.lineHeight ?? 28;
  return lines.map((line, i) => text(x, y + i * lineHeight, line, options)).join("\n");
}

function header(title, subtitle) {
  return [
    text(135, 92, title, { size: 36, weight: 700 }),
    text(135, 139, subtitle, { size: 21, fill: colors.muted }),
    `<g transform="translate(1460 88)">
      <circle cx="-12" cy="-12" r="10" fill="${colors.blue}"/><circle cx="12" cy="-12" r="10" fill="${colors.orange}"/>
      <circle cx="-12" cy="12" r="10" fill="${colors.gold}"/><circle cx="12" cy="12" r="10" fill="${colors.grey}"/>
    </g>`,
  ].join("\n");
}

function baseSvg(title, subtitle, source, body) {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
    <rect width="100%" height="100%" fill="#FFFFFF"/>
    ${header(title, subtitle)}
    ${body}
    ${text(135, 846, source, { size: 17, fill: colors.muted })}
  </svg>`;
}

function scaleY(value, min, max) {
  return plot.y + plot.h - ((value - min) / (max - min)) * plot.h;
}

function axis(min, max, ticks, ylabel, categories, categoryXs, formatTick = (v) => `${v}`) {
  const parts = [];
  for (const tick of ticks) {
    const y = scaleY(tick, min, max);
    parts.push(`<line x1="${plot.x}" y1="${y}" x2="${plot.x + plot.w}" y2="${y}" stroke="${colors.grid}" stroke-width="1"/>`);
    parts.push(text(plot.x - 18, y + 7, formatTick(tick), { size: 18, fill: colors.muted, anchor: "end" }));
  }
  parts.push(`<line x1="${plot.x}" y1="${plot.y + plot.h}" x2="${plot.x + plot.w}" y2="${plot.y + plot.h}" stroke="${colors.grid}" stroke-width="2"/>`);
  parts.push(`<text x="42" y="${plot.y + plot.h / 2}" transform="rotate(-90 42 ${plot.y + plot.h / 2})" font-family="Arial, Helvetica, sans-serif" font-size="19" fill="${colors.muted}" text-anchor="middle">${esc(ylabel)}</text>`);
  categories.forEach((category, i) => parts.push(text(categoryXs[i], plot.y + plot.h + 45, category, { size: 20, weight: 600, anchor: "middle" })));
  return parts.join("\n");
}

function legend(items, y = 190) {
  let x = 135;
  return items.map(({ label, color, open = false }) => {
    const swatch = open
      ? `<rect x="${x}" y="${y - 18}" width="24" height="18" rx="2" fill="${color.fill}" stroke="${color.stroke}" stroke-width="3"/>`
      : `<rect x="${x}" y="${y - 18}" width="24" height="18" rx="2" fill="${color}"/>`;
    const item = `${swatch}${text(x + 36, y - 2, label, { size: 19 })}`;
    x += 44 + label.length * 11.2;
    return item;
  }).join("\n");
}

async function save(name, svg) {
  const svgPath = path.join(outputDir, `${name}.svg`);
  const pngPath = path.join(outputDir, `${name}.png`);
  await fs.writeFile(svgPath, svg, "utf8");
  await sharp(Buffer.from(svg)).png().toFile(pngPath);
}

// Chart 1 — headline versus organic growth.
{
  const fy = ["FY2024", "FY2025", "FY2026"];
  const reported = [4.5, -0.4, 8.3];
  const organic = [2.3, 1.3, 6.6];
  const min = -2;
  const max = 10;
  const centers = fy.map((_, i) => plot.x + plot.w * (i + 0.5) / fy.length);
  const barW = 116;
  const gap = 16;
  const parts = [
    legend([
      { label: "Reported sales growth", color: { fill: colors.blueLight, stroke: colors.blue }, open: true },
      { label: "Organic sales growth", color: { fill: colors.orangeLight, stroke: colors.orange }, open: true },
    ]),
    axis(min, max, [-2, 0, 2, 4, 6, 8, 10], "Growth (%)", fy, centers, (v) => `${v}%`),
  ];
  const y0 = scaleY(0, min, max);
  parts.push(`<line x1="${plot.x}" y1="${y0}" x2="${plot.x + plot.w}" y2="${y0}" stroke="${colors.ink}" stroke-width="2"/>`);
  for (let i = 0; i < fy.length; i++) {
    for (const [j, value, fill, stroke] of [[0, reported[i], colors.blueLight, colors.blue], [1, organic[i], colors.orangeLight, colors.orange]]) {
      const x = centers[i] + (j === 0 ? -(barW + gap / 2) : gap / 2);
      const y = scaleY(Math.max(value, 0), min, max);
      const h = Math.abs(scaleY(value, min, max) - y0);
      parts.push(`<rect x="${x}" y="${Math.min(y, y0)}" width="${barW}" height="${h}" fill="${fill}" stroke="${stroke}" stroke-width="3"/>`);
      parts.push(text(x + barW / 2, value >= 0 ? y - 14 : y0 + h + 28, `${value.toFixed(1)}%`, { size: 20, weight: 700, anchor: "middle" }));
    }
  }
  await save("01_reported_vs_organic_growth", baseSvg(
    "Sales Growth Is Not the Same as Organic Growth",
    "Parker-Hannifin annual growth; percentage change",
    "Source: Parker FY2024, FY2025 and FY2026 earnings releases; workbook sheets 3 Parker 3Y Trend and 2 Master Dataset.",
    parts.join("\n"),
  ));
}

// Chart 2 — segment organic growth.
{
  const fy = ["FY2024", "FY2025", "FY2026"];
  const series = [
    { label: "North America", values: [-2.2, -3.7, 3.1], color: colors.blue },
    { label: "International", values: [-2.0, -1.9, 3.9], color: colors.gold },
    { label: "Aerospace Systems", values: [17.2, 12.6, 13.4], color: colors.orange },
  ];
  const min = -6;
  const max = 20;
  const centers = fy.map((_, i) => plot.x + plot.w * (i + 0.5) / fy.length);
  const barW = 92;
  const parts = [legend(series.map(({ label, color }) => ({ label, color }))), axis(min, max, [-5, 0, 5, 10, 15, 20], "Organic growth (%)", fy, centers, (v) => `${v}%`)];
  const y0 = scaleY(0, min, max);
  parts.push(`<line x1="${plot.x}" y1="${y0}" x2="${plot.x + plot.w}" y2="${y0}" stroke="${colors.ink}" stroke-width="2"/>`);
  series.forEach((s, j) => {
    s.values.forEach((value, i) => {
      const x = centers[i] + (j - 1) * (barW + 12) - barW / 2;
      const yValue = scaleY(value, min, max);
      parts.push(`<rect x="${x}" y="${Math.min(yValue, y0)}" width="${barW}" height="${Math.abs(y0 - yValue)}" fill="${s.color}" stroke="#FFFFFF" stroke-width="2"/>`);
      parts.push(text(x + barW / 2, value >= 0 ? yValue - 13 : yValue + 28, `${value.toFixed(1)}%`, { size: 18, weight: 700, anchor: "middle" }));
    });
  });
  await save("02_segment_organic_growth", baseSvg(
    "Consolidated Growth Hides Different Business Cycles",
    "Parker-Hannifin organic sales growth by segment; percentage change",
    "Source: Parker FY2024, FY2025 and FY2026 earnings releases; workbook sheet 4 Parker Segments.",
    parts.join("\n"),
  ));
}

// Chart 3 — adjusted margin trajectory with three meaningful segment comparators.
{
  const fy = ["FY2024", "FY2025", "FY2026"];
  const series = [
    { label: "North America", values: [24.6, 25.5, 26.3], color: colors.blue, marker: "circle" },
    { label: "International", values: [23.6, 24.5, 25.8], color: colors.gold, marker: "square" },
    { label: "Aerospace Systems", values: [26.6, 28.5, 29.9], color: colors.orange, marker: "diamond" },
  ];
  const min = 22;
  const max = 32;
  const centers = fy.map((_, i) => plot.x + 150 + (plot.w - 300) * i / (fy.length - 1));
  const parts = [legend(series.map(({ label, color }) => ({ label, color }))), axis(min, max, [22, 24, 26, 28, 30, 32], "Adjusted margin (%)", fy, centers, (v) => `${v}%`)];
  for (const s of series) {
    const points = s.values.map((value, i) => `${centers[i]},${scaleY(value, min, max)}`).join(" ");
    parts.push(`<polyline points="${points}" fill="none" stroke="${s.color}" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"/>`);
    s.values.forEach((value, i) => {
      const x = centers[i];
      const y = scaleY(value, min, max);
      const shape = s.marker === "square"
        ? `<rect x="${x - 9}" y="${y - 9}" width="18" height="18" fill="#FFFFFF" stroke="${s.color}" stroke-width="5"/>`
        : s.marker === "diamond"
          ? `<rect x="${x - 8}" y="${y - 8}" width="16" height="16" transform="rotate(45 ${x} ${y})" fill="#FFFFFF" stroke="${s.color}" stroke-width="5"/>`
          : `<circle cx="${x}" cy="${y}" r="9" fill="#FFFFFF" stroke="${s.color}" stroke-width="5"/>`;
      parts.push(shape);
      const labelY = s.label === "International" ? y + 34 : y - 20;
      parts.push(text(x, labelY, `${value.toFixed(1)}%`, { size: 18, weight: 700, anchor: "middle", fill: s.color }));
    });
  }
  await save("03_adjusted_segment_margin", baseSvg(
    "Growth Matters More When Margin Holds or Expands",
    "Adjusted segment operating margin; percent of segment sales",
    "Source: Parker FY2024, FY2025 and FY2026 earnings releases; workbook sheet 4 Parker Segments.",
    parts.join("\n"),
  ));
}

// Chart 4 — FY2026 reported versus adjusted margin.
{
  const categories = ["North America", "International", "Aerospace", "Total Parker"];
  const reported = [24.3, 23.1, 26.0, 24.5];
  const adjusted = [26.3, 25.8, 29.9, 27.3];
  const min = 0;
  const max = 35;
  const centers = categories.map((_, i) => plot.x + plot.w * (i + 0.5) / categories.length);
  const barW = 92;
  const gap = 12;
  const parts = [
    legend([{ label: "Reported", color: { fill: colors.greyLight, stroke: colors.grey }, open: true }, { label: "Adjusted", color: { fill: colors.blue, stroke: colors.blue }, open: true }]),
    axis(min, max, [0, 5, 10, 15, 20, 25, 30, 35], "Operating margin (%)", categories, centers, (v) => `${v}%`),
  ];
  categories.forEach((_, i) => {
    [[reported[i], colors.greyLight, colors.grey, -1], [adjusted[i], colors.blue, colors.blue, 1]].forEach(([value, fill, stroke, side]) => {
      const x = centers[i] + side * (barW + gap) / 2 - barW / 2;
      const y = scaleY(value, min, max);
      parts.push(`<rect x="${x}" y="${y}" width="${barW}" height="${plot.y + plot.h - y}" fill="${fill}" stroke="${stroke}" stroke-width="3"/>`);
      parts.push(text(x + barW / 2, y - 14, `${value.toFixed(1)}%`, { size: 18, weight: 700, anchor: "middle" }));
    });
  });
  await save("04_reported_vs_adjusted_margin", baseSvg(
    "Always Check What “Adjusted” Removes",
    "FY2026 reported and adjusted segment operating margin; percent of sales",
    "Source: Parker FY2026 earnings release; workbook sheets 4 Parker Segments and 7 GAAP vs Adjusted.",
    parts.join("\n"),
  ));
}

// Chart 5 — operating cash flow versus free cash flow.
{
  const fy = ["FY2024", "FY2025", "FY2026"];
  const ocf = [3384.329, 3776, 4364];
  const fcf = [2984.217, 3341, 3905];
  const conversion = [null, 95, 107];
  const min = 0;
  const max = 5000;
  const centers = fy.map((_, i) => plot.x + plot.w * (i + 0.5) / fy.length);
  const barW = 116;
  const gap = 16;
  const parts = [
    legend([{ label: "Operating cash flow", color: { fill: colors.blueLight, stroke: colors.blue }, open: true }, { label: "Free cash flow", color: { fill: colors.orange, stroke: colors.orange }, open: true }]),
    axis(min, max, [0, 1000, 2000, 3000, 4000, 5000], "USD millions", fy, centers, (v) => v === 0 ? "$0" : `$${v / 1000}bn`),
  ];
  fy.forEach((_, i) => {
    [[ocf[i], colors.blueLight, colors.blue, -1, "OCF"], [fcf[i], colors.orange, colors.orange, 1, "FCF"]].forEach(([value, fill, stroke, side, label]) => {
      const x = centers[i] + side * (barW + gap) / 2 - barW / 2;
      const y = scaleY(value, min, max);
      parts.push(`<rect x="${x}" y="${y}" width="${barW}" height="${plot.y + plot.h - y}" fill="${fill}" stroke="${stroke}" stroke-width="3"/>`);
      parts.push(text(x + barW / 2, y - 14, `$${(value / 1000).toFixed(2)}bn`, { size: 18, weight: 700, anchor: "middle" }));
      if (label === "FCF" && conversion[i] !== null) {
        parts.push(multilineText(x + barW / 2, y + 66, ["FCF conversion", `${conversion[i]}%`], { size: 17, weight: 700, fill: "#FFFFFF", anchor: "middle", lineHeight: 24 }));
      }
    });
  });
  await save("05_cash_conversion", baseSvg(
    "Profit Must Survive the Trip to Cash",
    "Operating cash flow and free cash flow; USD millions",
    "Source: Parker FY2024, FY2025 and FY2026 earnings releases/presentation; FCF = operating cash flow less capital expenditures.",
    parts.join("\n"),
  ));
}

// Peer figure — common Aerospace segment, aligned June 2026 quarter.
{
  const rows = [
    {
      company: "Parker Aerospace",
      period: "Fiscal Q4 ended June 30",
      growth: 13.3,
      fill: colors.orange,
      stroke: colors.orange,
      context: ["Adjusted margin 29.8%", "+80 bps YoY"],
    },
    {
      company: "Eaton Aerospace",
      period: "Calendar Q2 ended June 30",
      growth: 7.0,
      fill: colors.blue,
      stroke: colors.blue,
      context: ["Reported margin 22.8%", "+60 bps YoY"],
    },
    {
      company: "Honeywell Aerospace",
      period: "Calendar Q2 ended June 27",
      growth: 5.0,
      fill: colors.blueLight,
      stroke: colors.blue,
      context: ["Adjusted EBIT -7%", "Margin rate not disclosed"],
    },
  ];
  const x0 = 500;
  const barW = 700;
  const max = 15;
  const ys = [315, 475, 635];
  const parts = [];

  for (const tick of [0, 5, 10, 15]) {
    const x = x0 + barW * tick / max;
    parts.push(`<line x1="${x}" y1="245" x2="${x}" y2="700" stroke="${colors.grid}" stroke-width="1"/>`);
    parts.push(text(x, 732, `${tick}%`, { size: 18, fill: colors.muted, anchor: "middle" }));
  }
  parts.push(text(1310, 226, "Profitability signal", { size: 18, weight: 700 }));
  parts.push(text(1310, 251, "Context only; definitions differ", { size: 15, fill: colors.muted }));

  rows.forEach((row, i) => {
    const y = ys[i];
    const width = barW * row.growth / max;
    parts.push(text(465, y - 7, row.company, { size: 22, weight: 700, anchor: "end" }));
    parts.push(text(465, y + 23, row.period, { size: 16, fill: colors.muted, anchor: "end" }));
    parts.push(`<rect x="${x0}" y="${y - 36}" width="${width}" height="72" rx="4" fill="${row.fill}" stroke="${row.stroke}" stroke-width="3"/>`);
    const labelFill = row.company === "Honeywell Aerospace" ? colors.ink : "#FFFFFF";
    parts.push(text(x0 + width - 16, y + 9, `${row.growth.toFixed(1)}%`, { size: 22, weight: 700, fill: labelFill, anchor: "end" }));
    parts.push(multilineText(1310, y - 5, row.context, { size: 17, fill: colors.ink, lineHeight: 25 }));
  });

  parts.push(text(500, 774, "Organic sales growth (%)", { size: 18, fill: colors.muted }));
  parts.push(text(135, 807, "Moog omitted: no organic Aerospace-segment growth was disclosed. Margin notes are not plotted because definitions differ.", { size: 16, fill: colors.muted }));

  await save("05_aerospace_peer_comparison", baseSvg(
    "Aerospace Organic Sales Growth, June 2026 Quarter",
    "Parker fiscal Q4; Eaton and Honeywell calendar Q2; company-defined organic growth",
    "Sources: Parker FY2026 Q4, Eaton Q2 2026 and Honeywell Aerospace Q2 2026 earnings releases.",
    parts.join("\n"),
  ));
}

console.log(`Created article SVG and PNG charts in ${outputDir}`);
