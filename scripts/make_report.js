// Builds the one-page summary report as Word (.docx) and as HTML (printed to PDF with Edge).
const fs = require("fs");
const path = require("path");
const d = require("docx");

const root = path.resolve(__dirname, "..");
const out = path.join(root, "report");
const shot = path.join(root, "screenshots", "01_Dashboard_Network_Overview.png");

const title = "Smart City Bike Sharing - One-Page Summary";
const meta = "Prepared by: Oviya  |  Tool: Power BI  |  Data: 2,856 stations, 25 contract cities (single status snapshot)";
const kpis = [["Stations", "2,856"], ["Docks", "57,203"], ["Bikes available", "19,646"], ["Availability", "34.3%"], ["Closed stations", "7.2%"], ["Offline docks", "9.5%"]];
const findings = [
  ["Largest networks", "Lyon (448 stations), Toulouse (431) and Brussels (357)."],
  ["Best availability", "Lund 54.0%, Ljubljana 49.2%, Namur 47.1% (the 12-station JCDecaux test entry is excluded)."],
  ["Underperforming (7)", "Vilnius, Rouen, Cergy-Pontoise, Mulhouse, Santander, Marseille (all under 3% availability, 40-97% closed) and Lillestrom (63% closed)."],
  ["Wasted capacity", "5,455 docks report neither a bike nor a free space. Marseille alone has 1,173 (62.5% of its docks)."],
  ["Empty stations", "516 open stations (19.5%) had no bike. Typical station: median 5 bikes, mean 6.9, std. dev. 7.4."],
];
const recs = [
  "Repair or formally retire closed stations in the seven underperforming cities, starting with Marseille and Vilnius.",
  "Run dock health checks where the offline share is high (Vilnius 78%, Marseille 62%, Rouen 26%).",
  "Rebalance bikes towards empty stations at peak times and set a minimum-bikes alert per station.",
  "Fix data quality: 11 stations have coordinates far from their city, and a test contract is mixed into live data.",
  "Collect trips, distance, revenue and cost so that revenue per km, yearly revenue and cost efficiency can be measured.",
];
const limit = "Data limits: the dataset has no revenue, distance or cost fields, so those example questions cannot be answered; availability, closed stations and offline docks are used as efficiency measures instead. It is one snapshot, so it shows no usage trend (92% of stations last reported in 2025).";

// ---------------- Word
const W = 10466; // A4 text width in DXA with 0.5" margins
const run = (text, o = {}) => new d.TextRun({ text, font: "Calibri", size: 19, ...o });
const para = (text, o = {}, p = {}) => new d.Paragraph({ children: [run(text, o)], spacing: { after: 40 }, ...p });
const head = (text) => para(text, { bold: true, size: 23, color: "14532D" }, { spacing: { before: 110, after: 60 } });
const cell = (children, width, fill) => new d.TableCell({
  width: { size: width, type: d.WidthType.DXA }, margins: { top: 30, bottom: 30, left: 80, right: 80 },
  shading: fill ? { fill, type: d.ShadingType.CLEAR, color: "auto" } : undefined, children,
});
const kw = Math.floor(W / kpis.length);
const kpiTable = new d.Table({
  width: { size: kw * kpis.length, type: d.WidthType.DXA }, columnWidths: kpis.map(() => kw),
  rows: [new d.TableRow({ children: kpis.map(([k, v]) => cell([
    para(v, { bold: true, size: 28, color: "14532D" }, { alignment: d.AlignmentType.CENTER, spacing: { after: 0 } }),
    para(k, { size: 16 }, { alignment: d.AlignmentType.CENTER, spacing: { after: 0 } })], kw, "E8F1EB")) })],
});
const findTable = new d.Table({
  width: { size: W, type: d.WidthType.DXA }, columnWidths: [2100, W - 2100],
  rows: findings.map(([k, v]) => new d.TableRow({ children: [
    cell([para(k, { bold: true, size: 18 }, { spacing: { after: 0 } })], 2100, "E8F1EB"),
    cell([para(v, { size: 18 }, { spacing: { after: 0 } })], W - 2100)] })),
});
const doc = new d.Document({
  numbering: { config: [{ reference: "b", levels: [{ level: 0, format: d.LevelFormat.BULLET, text: "\u2022", alignment: d.AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 240 } } } }] }] },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 600, bottom: 600, left: 720, right: 720 } } },
    children: [
      para(title, { bold: true, size: 32, color: "14532D" }),
      para(meta, { size: 17, color: "555555" }),
      kpiTable,
      new d.Paragraph({ spacing: { before: 100 }, alignment: d.AlignmentType.CENTER, children: [new d.ImageRun({ type: "png", data: fs.readFileSync(shot), transformation: { width: 560, height: 315 } })] }),
      head("Key findings"), findTable,
      head("Recommendations"),
      ...recs.map((r) => new d.Paragraph({ numbering: { reference: "b", level: 0 }, spacing: { after: 10 }, children: [run(r, { size: 18 })] })),
      para(limit, { italics: true, size: 16, color: "555555" }, { spacing: { before: 80 } }),
    ],
  }],
});

// ---------------- HTML (for the PDF)
const esc = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;");
const img = "data:image/png;base64," + fs.readFileSync(shot).toString("base64");
const html = `<!doctype html><meta charset="utf-8"><title>${title}</title><style>
@page{size:A4;margin:11mm 12mm}body{font:9.6pt Calibri,Arial,sans-serif;margin:0;color:#111}
h1{color:#14532D;font-size:17pt;margin:0}h2{color:#14532D;font-size:11.5pt;margin:7px 0 4px}
.m{color:#555;font-size:8.6pt;margin:2px 0 7px}.k{display:flex;gap:5px}.k div{flex:1;background:#E8F1EB;text-align:center;padding:5px 0}
.k b{display:block;color:#14532D;font-size:14pt}img{width:100%;margin-top:7px}
table{border-collapse:collapse;width:100%}td{border:1px solid #bbb;padding:3px 6px;vertical-align:top}td:first-child{background:#E8F1EB;font-weight:bold;width:21%}
ul{margin:0;padding-left:16px}.l{color:#555;font-style:italic;font-size:8.4pt;margin-top:6px}</style>
<h1>${title}</h1><div class="m">${esc(meta)}</div>
<div class="k">${kpis.map(([k, v]) => `<div><b>${v}</b>${k}</div>`).join("")}</div>
<img src="${img}"><h2>Key findings</h2><table>${findings.map(([k, v]) => `<tr><td>${k}</td><td>${esc(v)}</td></tr>`).join("")}</table>
<h2>Recommendations</h2><ul>${recs.map((r) => `<li>${esc(r)}</li>`).join("")}</ul><div class="l">${limit}</div>`;

fs.mkdirSync(out, { recursive: true });
fs.writeFileSync(path.join(process.argv[2] || out, "summary.html"), html);
d.Packer.toBuffer(doc).then((b) => { fs.writeFileSync(path.join(out, "Bike_Sharing_Summary_Report.docx"), b); console.log("ok"); });


