// Builds the six decks from data/*.json (written by build_models.py).
//   node build_decks.js [path/to/apply_theme.js]
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");

const APPLY = process.argv[2] || process.env.APPLY_THEME;
const { applyTheme } = APPLY ? require(path.resolve(APPLY)) : { applyTheme: null };

const PALETTES = {
  "Food & Beverage": { dark: "3A1F16", accent: "D9822B", mid: "8C4A2F", tint: "FBF0E4" },
  "Hospitality":     { dark: "0E3B43", accent: "E07A5F", mid: "3D7A80", tint: "E6F2F2" },
  "Healthcare":      { dark: "12355B", accent: "21A79A", mid: "4A78A8", tint: "E5F4F2" },
  "Manufacturing":   { dark: "26292E", accent: "3E7CB1", mid: "7A8592", tint: "EDF2F7" },
  "Construction":    { dark: "22303C", accent: "E4572E", mid: "6B7B8C", tint: "F1F3F5" },
  "Oil & Gas":       { dark: "0B1F2A", accent: "C9971C", mid: "3F6674", tint: "F3F0E6" },
};
const GREY = "6B7280", INK = "1F2328", RED = "B23A48", GREEN = "2E7D4F", LINE = "D9DDE3";

const m1 = (v) => (v < 0 ? "(" : "") + "$" + Math.abs(v).toFixed(1) + "m" + (v < 0 ? ")" : "");
const m0 = (v) => "$" + Math.round(v) + "m";
const pc = (v, d = 1) => (v * 100).toFixed(d) + "%";
const xx = (v, d = 2) => (v == null ? "n/a" : v.toFixed(d) + "x");
const num = (v) => Math.round(v).toLocaleString("en-US");
const FY = (i) => ["FY23", "FY24", "FY25", "FY26E", "FY27", "FY28", "FY29", "FY30", "FY31"][i];

function build(d) {
  const P = PALETTES[d.industry];
  const THEME = {
    name: d.name.replace(/&/g, "and"),
    headFontFace: "Cambria", bodyFontFace: "Calibri",
    colors: { dk1: INK, lt1: "FFFFFF", dk2: P.dark, lt2: P.tint, accent1: P.accent, accent2: P.mid,
      accent3: "9AA3AE", accent4: RED, accent5: GREEN, accent6: "C7CDD4", hlink: P.accent, folHlink: P.mid },
  };
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.author = "Anshaj K";
  pres.company = "Portfolio case study";
  pres.title = `${d.name}: ${d.kind === "investor" ? "investor presentation" : "lender presentation"}`;
  const C = pres.SchemeColor;
  const R = d.results, B = R.base;
  const isInv = d.kind === "investor";
  const seg0 = d.segments[0];
  const footerText = `${d.name}  ·  Fictional company, portfolio case study  ·  US$ unless stated`;

  pres.defineSlideMaster({
    title: "Title", background: { color: P.dark },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 1.55, w: 8.6, h: 1.2, fontFace: "Cambria", fontSize: 40, bold: true, color: "FFFFFF", valign: "bottom", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 2.85, w: 8.6, h: 0.9, fontSize: 18, color: "FFFFFF", valign: "top", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "Content", background: { color: "FFFFFF" },
    margin: [0.5, 0.5, 0.55, 0.5],
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.3, w: 9.0, h: 0.7, fontFace: "Cambria", fontSize: 22, bold: true, color: P.dark, valign: "middle", align: "left", margin: 0 }, text: "" } },
      { text: { text: footerText, options: { x: 0.5, y: 5.22, w: 8.0, h: 0.25, fontSize: 9, color: GREY, margin: 0 } } },
    ],
    slideNumber: { x: 9.1, y: 5.22, w: 0.4, h: 0.25, fontSize: 9, color: GREY, align: "right" },
  });

  const ttl = (s, t) => s.addText(t, { placeholder: "title" });
  const box = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, margin: 0, fontSize: 14, color: INK, valign: "top" }, o));
  const card = (s, x, y, w, h, fill, name) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: { color: fill }, objectName: name });
  const chartBase = () => ({
    catAxisLabelColor: GREY, valAxisLabelColor: GREY, catAxisLabelFontSize: 11, valAxisLabelFontSize: 10,
    catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt", dataLabelFontFace: "+mn-lt", legendFontFace: "+mn-lt",
    titleFontFace: "+mn-lt", dataLabelFontSize: 10, dataLabelColor: INK, legendFontSize: 11, legendColor: INK,
    valGridLine: { color: "E5E7EB", size: 0.5 }, catGridLine: { style: "none" },
    catAxisLineShow: true, valAxisLineShow: false, titleColor: INK, titleFontSize: 12,
  });
  const stat = (s, x, y, w, big, label, color) => {
    box(s, big, { x, y, w, h: 0.55, fontSize: 28, bold: true, color: color || P.dark, fontFace: "Cambria", valign: "bottom" });
    box(s, label, { x, y: y + 0.58, w, h: 0.45, fontSize: 12, color: GREY });
  };
  const numCircle = (s, x, y, n) => {
    s.addShape(pres.shapes.OVAL, { x, y, w: 0.42, h: 0.42, fill: { color: P.accent }, line: { color: P.accent }, objectName: `marker ${n}` });
    s.addText(String(n), { isTextBox: true, x, y, w: 0.42, h: 0.42, align: "center", valign: "middle", fontSize: 14, bold: true, color: "FFFFFF", margin: 0 });
  };
  const sec = (t) => pres.addSection({ title: t });
  let section = "";
  const slide = (master, t) => {
    const s = pres.addSlide({ masterName: master, sectionTitle: section });
    if (t) ttl(s, t);
    return s;
  };

  // derived numbers -----------------------------------------------------------
  const H = 3; // FY26E index
  const revCagrH = Math.pow(B.revenue[H] / B.revenue[0], 1 / 3) - 1;
  const revCagrF = Math.pow(B.revenue[8] / B.revenue[H], 1 / 5) - 1;
  const segMix = d.segments.map((sg, k) => B.seg_rev[k][H]);
  const unitLbl = seg0.unit_label;

  // ======================================================================= 1 cover
  section = "Introduction"; sec(section);
  let s = slide("Title");
  s.addText(d.name, { placeholder: "title" });
  s.addText(d.tagline, { placeholder: "body" });
  box(s, isInv ? `Series B investor presentation  ·  ${m0(d.equity.amount)} equity raise  ·  January 2027`
               : `Credit presentation  ·  ${m0(d.loan.amount)} ${d.loan.name.toLowerCase()}  ·  January 2027`,
      { x: 0.6, y: 0.55, w: 8.8, h: 0.4, fontSize: 14, color: P.accent, bold: true });
  box(s, `${d.industry}  ·  ${d.country}`, { x: 0.6, y: 4.3, w: 5, h: 0.3, fontSize: 12, color: "FFFFFF" });
  box(s, "Fictional company built for a portfolio case study. All names and figures are invented.",
      { x: 0.6, y: 4.65, w: 8.8, h: 0.3, fontSize: 11, color: "C9CED6", italic: true });
  s.addNotes(`${d.about} This deck is a case study; the company and numbers are invented.`);

  // ======================================================================= 2 highlights
  s = slide("Content", isInv ? "Why invest in " + d.name : "Credit highlights");
  d.highlights.forEach(([h, t], i) => {
    const x = 0.5 + (i % 2) * 4.6, y = 1.25 + Math.floor(i / 2) * 1.95;
    card(s, x, y, 4.4, 1.75, P.tint, `highlight card ${i + 1}`);
    numCircle(s, x + 0.25, y + 0.25, i + 1);
    box(s, h, { x: x + 0.85, y: y + 0.25, w: 3.35, h: 0.42, fontSize: 17, bold: true, color: P.dark, valign: "middle" });
    box(s, t, { x: x + 0.85, y: y + 0.75, w: 3.35, h: 0.9, fontSize: 14 });
  });
  s.addNotes("Four reasons, each backed by a number in the model.");

  // ======================================================================= 3 snapshot
  s = slide("Content", `${d.name} at a glance`);
  box(s, d.about, { x: 0.5, y: 1.2, w: 4.6, h: 1.0, fontSize: 14 });
  const kp = [
    [m1(B.revenue[H]), "FY2026E revenue"],
    [pc(B.margin[H]), "FY2026E EBITDA margin"],
    [seg0.units[H] > 1000 ? num(seg0.units[H]) : String(seg0.units[H]), unitLbl + " today"],
    [pc(revCagrH, 0), "Revenue growth a year, FY23-FY26"],
  ];
  kp.forEach(([b, l], i) => stat(s, 0.5 + (i % 2) * 2.35, 2.45 + Math.floor(i / 2) * 1.2, 2.2, b, l));
  s.addChart(pres.charts.DOUGHNUT, [{ name: "FY2026E revenue", labels: d.segments.map((x) => x.name), values: segMix.map((v) => +v.toFixed(1)) }],
    Object.assign(chartBase(), { x: 5.4, y: 1.15, w: 4.1, h: 3.9, holeSize: 58, chartColors: [P.accent, P.mid, "9AA3AE"],
      showTitle: true, title: "FY2026E revenue by segment ($m)", showLegend: true, legendPos: "b",
      showValue: true, showPercent: false, dataLabelColor: "FFFFFF", dataLabelFontSize: 12, dataLabelFontBold: true }));

  // ======================================================================= 4 track record
  section = "Performance"; sec(section);
  s = slide("Content", `Revenue up ${pc(B.revenue[H] / B.revenue[0] - 1, 0)} in three years, with margins widening`);
  s.addChart(pres.charts.BAR, [
    { name: "Revenue", labels: [0, 1, 2, 3].map(FY), values: [0, 1, 2, 3].map((i) => +B.revenue[i].toFixed(1)) },
    { name: "EBITDA", labels: [0, 1, 2, 3].map(FY), values: [0, 1, 2, 3].map((i) => +B.ebitda[i].toFixed(1)) },
  ], Object.assign(chartBase(), { x: 0.5, y: 1.15, w: 5.9, h: 3.95, barDir: "col", barGapWidthPct: 60,
    chartColors: [P.mid, P.accent], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0",
    showLegend: true, legendPos: "t", valAxisHidden: true, valGridLine: { style: "none" },
    showTitle: false }));
  stat(s, 6.8, 1.25, 2.7, pc(B.margin[0]) + " → " + pc(B.margin[H]), "EBITDA margin, FY23 to FY26E");
  stat(s, 6.8, 2.5, 2.7, m1(B.net_income[H]), "FY2026E net income");
  stat(s, 6.8, 3.75, 2.7, seg0.util.hist[0] === seg0.util.hist[3] ? `${seg0.units[0]} → ${seg0.units[3]}` : pc(seg0.util.hist[0], 0) + " → " + pc(seg0.util.hist[3], 0), seg0.util.hist[0] === seg0.util.hist[3] ? unitLbl + ", FY23 to FY26E" : seg0.util_label + ", FY23 to FY26E");
  s.addNotes("History FY2023-FY2025, FY2026 is the current-year estimate. US$ millions.");

  // ======================================================================= 5 unit economics / operating KPIs
  if (seg0.type === "cap" && d.capex_per_unit > 0) {
    const u = seg0.util.hist[3], pr = seg0.price.hist[3];
    const r0 = pr * seg0.factor * u;
    const r1 = d.segments[1] ? r0 * d.segments[1].pct.hist[3] : 0;
    const contrib = r0 * (1 - seg0.varcost) + r1 * (1 - (d.segments[1] ? d.segments[1].varcost : 0));
    const pay = d.capex_per_unit / contrib;
    const per = unitLbl.replace(/s$/, "").toLowerCase();
    const k = (v) => (v < 1 ? "$" + Math.round(v * 1000) + "k" : "$" + v.toFixed(2) + "m");
    s = slide("Content", `Each new ${per} pays back its build cost in about ${pay.toFixed(1)} years`);
    s.addChart(pres.charts.BAR, [{ name: `Per ${per}, $m`, labels: [`Build cost`, `Revenue a year`, `Contribution a year`],
      values: [d.capex_per_unit, r0 + r1, contrib].map((v) => +v.toFixed(3)) }],
      Object.assign(chartBase(), { x: 0.5, y: 1.15, w: 5.4, h: 3.95, barDir: "bar", chartColors: [P.mid, P.accent, P.dark],
        invertedColors: [], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: d.capex_per_unit < 1 ? "0.000" : "0.00",
        showLegend: false, valAxisHidden: true, valGridLine: { style: "none" }, showTitle: true,
        title: `Economics of one mature ${per} at FY2026E prices ($m)`, catAxisLabelFontSize: 12 }));
    stat(s, 6.3, 1.25, 3.2, k(d.capex_per_unit), `Build and fit-out cost per ${per}`);
    stat(s, 6.3, 2.45, 3.2, pc(contrib / (r0 + r1), 0), `Contribution margin before central costs`);
    stat(s, 6.3, 3.65, 3.2, pay.toFixed(1) + " years", "Simple payback");
    s.addNotes(`Mature ${per}: ${seg0.util_label.toLowerCase()} ${pc(u, 0)}, ${seg0.price_label.toLowerCase()} ${num(pr)}. Contribution is revenue less variable costs, before central overheads.`);
  }

  // ======================================================================= 6 growth plan
  section = isInv ? "Growth plan" : "Transaction"; sec(section);
  if (!isInv) {
    s = slide("Content", `${m0(d.loan.amount)} ${d.loan.name.toLowerCase()}: indicative terms`);
    const L = d.loan;
    const rows = [["Borrower", d.name], ["Facility", `${L.name}, ${m1(L.amount)}`], ["Tenor", L.tenor], ["Grace period", L.grace],
      ["Repayment", L.profile], ["Interest rate", `${pc(L.rate, 2)} fixed (all-in)`], ["Arrangement fee", pc(L.fee, 2)],
      ["Security", L.security],
      ["Financial covenants", `Net debt / EBITDA at most ${d.covenants.lev.toFixed(2)}x; DSCR at least ${d.covenants.dscr.toFixed(2)}x, tested yearly`]];
    s.addTable(rows.map(([a, b]) => [{ text: a, options: { bold: true, color: P.dark, fill: { color: P.tint } } }, { text: b }]),
      { x: 0.5, y: 1.15, w: 5.6, colW: [1.55, 4.05], fontSize: 11, fontFace: "Calibri", color: INK, border: { type: "solid", pt: 0.5, color: LINE }, valign: "middle", rowH: 0.4 });
    // sources & uses
    box(s, "Sources and uses ($m)", { x: 6.4, y: 1.15, w: 3.1, h: 0.35, fontSize: 14, bold: true, color: P.dark });
    const su = [[{ text: "Sources", options: { bold: true } }, { text: "", options: {} }], [L.name, L.amount.toFixed(1)],
      [{ text: "Uses", options: { bold: true } }, ""], ...d.uses.map(([a, v]) => [a, v.toFixed(1)]),
      [{ text: "Total", options: { bold: true } }, { text: d.uses.reduce((a, b) => a + b[1], 0).toFixed(1), options: { bold: true } }]];
    s.addTable(su.map((r) => r.map((c, j) => (typeof c === "string" ? { text: c, options: { align: j ? "right" : "left" } } : Object.assign(c, { options: Object.assign({ align: j ? "right" : "left" }, c.options) })))),
      { x: 6.4, y: 1.55, w: 3.1, colW: [2.35, 0.75], fontSize: 11, color: INK, border: { type: "solid", pt: 0.5, color: LINE }, rowH: 0.34 });
    s.addNotes("Indicative terms for discussion; the loan is drawn on 1 January 2027 in the model.");
  }
  s = slide("Content", d.growth_title ? d.growth_title : isInv ? `From ${seg0.units[H]} to ${seg0.units[8]} ${unitLbl.toLowerCase()} by FY2031`
                             : `What the loan funds: ${seg0.units[H]} to ${seg0.units[8]} ${unitLbl.toLowerCase()}`);
  if (seg0.units[8] === seg0.units[H] || unitLbl.includes("$m")) {
    // order book company: show order book and burn
    s.addChart(pres.charts.BAR, [{ name: unitLbl, labels: [...Array(9).keys()].map(FY), values: seg0.units }],
      Object.assign(chartBase(), { x: 0.5, y: 1.15, w: 5.9, h: 3.95, barDir: "col", chartColors: [P.accent], showValue: true, dataLabelPosition: "outEnd",
        showLegend: false, valAxisHidden: true, valGridLine: { style: "none" }, showTitle: true, title: unitLbl }));
  } else {
    s.addChart(pres.charts.BAR, [{ name: unitLbl, labels: [...Array(9).keys()].map(FY), values: seg0.units }],
      Object.assign(chartBase(), { x: 0.5, y: 1.15, w: 5.9, h: 3.95, barDir: "col", chartColors: [P.accent], showValue: true, dataLabelPosition: "outEnd",
        showLegend: false, valAxisHidden: true, valGridLine: { style: "none" }, showTitle: true, title: `${unitLbl} at year end` }));
  }
  const capTot = d.capex_growth.reduce((a, b) => a + b, 0);
  stat(s, 6.8, 1.25, 2.7, m1(capTot), "Growth capex, FY2027-FY2031");
  if (isInv) {
    stat(s, 6.8, 2.5, 2.7, m0(d.equity.amount), "Series B equity" + (d.loan.amount ? ` plus ${m0(d.loan.amount)} loan` : ""));
  } else {
    stat(s, 6.8, 2.5, 2.7, m0(d.loan.amount), "New term loan");
  }
  stat(s, 6.8, 3.75, 2.7, pc(revCagrF, 0), "Revenue growth a year, FY26-FY31");

  // ======================================================================= 7 forecast
  section = "Forecast"; sec(section);
  const fI = [3, 4, 5, 6, 7, 8];
  s = slide("Content", `Base case: revenue reaches ${m0(B.revenue[8])} and EBITDA ${m0(B.ebitda[8])} by FY2031`);
  s.addChart(pres.charts.BAR, d.segments.map((sg, k) => ({ name: sg.name, labels: fI.map(FY), values: fI.map((i) => +B.seg_rev[k][i].toFixed(1)) })),
    Object.assign(chartBase(), { x: 0.5, y: 1.15, w: 5.0, h: 3.95, barDir: "col", barGrouping: "stacked", chartColors: [P.mid, P.accent],
      showValue: true, dataLabelPosition: "ctr", dataLabelFormatCode: "0", dataLabelColor: "FFFFFF", showLegend: true, legendPos: "t",
      valAxisHidden: true, valGridLine: { style: "none" }, showTitle: false }));
  const fr = [["$m", ...fI.map(FY)], ["Revenue", ...fI.map((i) => B.revenue[i].toFixed(1))], ["EBITDA", ...fI.map((i) => B.ebitda[i].toFixed(1))],
    ["Margin", ...fI.map((i) => pc(B.margin[i], 0))], ["Net income", ...fI.map((i) => B.net_income[i].toFixed(1))]];
  s.addTable(fr.map((r, ri) => r.map((c, j) => ({ text: c, options: { bold: ri === 0 || j === 0, align: j ? "right" : "left",
    fill: { color: ri === 0 ? P.dark : "FFFFFF" }, color: ri === 0 ? "FFFFFF" : INK } }))),
    { x: 5.7, y: 1.3, w: 3.8, colW: [0.86, 0.49, 0.49, 0.49, 0.49, 0.49, 0.49], fontSize: 10, border: { type: "solid", pt: 0.5, color: LINE }, rowH: 0.32, margin: 0.03 });
  box(s, (d.growth_text ? d.growth_text + " " : `Growth comes from new ${unitLbl.toLowerCase()} and from ${d.segments[1].name.toLowerCase()}, which grows faster than the core business. `) +
    `Margin moves from ${pc(B.margin[3], 0)} to ${pc(B.margin[8], 0)} as central costs are spread over a bigger base.`,
    { x: 5.7, y: 3.1, w: 3.8, h: 1.9, fontSize: 13, color: INK });

  if (isInv) {
    // ===================================================================== 8 scenarios
    s = slide("Content", R.down.moic >= 1.5 ? `Three cases: even the downside makes ${xx(R.down.moic, 1)} the money` : R.down.moic >= 1 ? "Three cases: the downside still returns the money" : "Three cases: the downside loses some capital");
    const sc = ["base", "down", "up"], nm = { base: "Base", down: "Downside", up: "Upside" };
    const hdr = ["", ...sc.map((k) => nm[k])];
    const rows = [hdr,
      ["FY2031 revenue", ...sc.map((k) => m1(R[k].revenue[8]))],
      ["FY2031 EBITDA", ...sc.map((k) => m1(R[k].ebitda[8]))],
      ["FY2031 EBITDA margin", ...sc.map((k) => pc(R[k].margin[8]))],
      ["Lowest year-end cash", ...sc.map((k) => m1(R[k].min_cash))],
      ["Investor money multiple", ...sc.map((k) => xx(R[k].moic))],
      ["Investor IRR", ...sc.map((k) => pc(R[k].irr))]];
    s.addTable(rows.map((r, ri) => r.map((c, j) => ({ text: c, options: { bold: ri === 0 || j === 0 || ri >= 5, align: j ? "right" : "left",
      fill: { color: ri === 0 ? P.dark : ri >= 5 ? P.tint : "FFFFFF" }, color: ri === 0 ? "FFFFFF" : INK } }))),
      { x: 0.5, y: 1.2, w: 5.6, colW: [2.3, 1.1, 1.1, 1.1], fontSize: 12, border: { type: "solid", pt: 0.5, color: LINE }, rowH: 0.42 });
    const g = seg0.price.g, cs = d.cost_shock;
    const avg = (a) => a.reduce((x, y) => x + y, 0) / a.length;
    box(s, [
      { text: "Downside", options: { bold: true, color: RED, breakLine: true } },
      { text: `${seg0.util_label} ${pc(avg(seg0.util.base) - avg(seg0.util.down), 0).replace("%", " points")} lower, price growth ${pc(g.down, 1)} a year, variable costs up ${pc(cs.down, 1).replace("%", " points")}.`, options: { breakLine: true } },
      { text: " ", options: { breakLine: true, fontSize: 6 } },
      { text: "Upside", options: { bold: true, color: GREEN, breakLine: true } },
      { text: `${seg0.util_label} ${pc(avg(seg0.util.up) - avg(seg0.util.base), 0).replace("%", " points")} higher and price growth ${pc(g.up, 1)} a year.` },
    ], { x: 6.4, y: 1.25, w: 3.1, h: 3.6, fontSize: 13 });
    if (R.down.moic < 1) s.addNotes("The downside loses some capital; see the risks slide for mitigants.");

    // ===================================================================== 9 the offer
    section = "The offer"; sec(section);
    s = slide("Content", `The offer: ${m0(d.equity.amount)} for ${pc(B.stake, 1)} of the company`);
    stat(s, 0.5, 1.2, 2.2, m0(d.equity.amount), "New equity (Series B)");
    stat(s, 2.8, 1.2, 2.2, m0(d.equity.pre), "Pre-money value");
    stat(s, 0.5, 2.45, 2.2, m0(B.post), "Post-money value");
    stat(s, 2.8, 2.45, 2.2, B.entry_ev_ebitda.toFixed(1) + "x", "Entry EV / FY2026E EBITDA");
    box(s, `Exit assumed at the end of FY2031 at ${d.exit_multiple.toFixed(1)}x EBITDA. Investor gets ${pc(B.stake, 1)} of equity value after debt.`,
      { x: 0.5, y: 3.8, w: 4.6, h: 0.9, fontSize: 13, color: INK });
    const uses = d.uses;
    s.addChart(pres.charts.DOUGHNUT, [{ name: "Use of funds", labels: uses.map((u) => u[0]), values: uses.map((u) => u[1]) }],
      Object.assign(chartBase(), { x: 5.3, y: 1.15, w: 4.2, h: 3.95, holeSize: 55, chartColors: [P.accent, P.mid, P.dark, "9AA3AE"],
        showTitle: true, title: d.loan.amount ? `Use of funds ($m): ${m0(d.equity.amount)} equity plus ${m0(d.loan.amount)} loan` : `Use of funds ($m, total ${m1(uses.reduce((a, b) => a + b[1], 0))})`, showLegend: true, legendPos: "b", legendFontSize: 10,
        showValue: true, showPercent: false, dataLabelColor: "FFFFFF", dataLabelFontSize: 11, dataLabelFontBold: true, dataLabelFormatCode: "0.0" }));
    if (d.loan.amount) s.addNotes(`Sources include a ${m0(d.loan.amount)} development loan alongside the equity.`);

    // ===================================================================== 10 returns
    s = slide("Content", `Base case returns ${xx(B.moic, 1)} the money, a ${pc(B.irr, 0)} IRR`);
    stat(s, 0.5, 1.2, 2.0, xx(B.moic, 1), "Money multiple (base)", P.accent);
    stat(s, 2.6, 1.2, 2.0, pc(B.irr, 0), "IRR over five years", P.accent);
    const brk = [["Exit EV (FY31 EBITDA x " + d.exit_multiple.toFixed(1) + ")", m1(B.exit_ev)], ["Less debt, plus cash", m1(B.exit_equity - B.exit_ev)],
      ["Equity value at exit", m1(B.exit_equity)], [`Investor share (${pc(B.stake, 1)})`, m1(B.proceeds)]];
    s.addTable(brk.map((r, i) => r.map((c, j) => ({ text: c, options: { bold: i === 3, align: j ? "right" : "left" } }))),
      { x: 0.5, y: 2.55, w: 4.1, colW: [2.9, 1.2], fontSize: 12, color: INK, border: { type: "solid", pt: 0.5, color: LINE }, rowH: 0.4 });
    const deltas = [-0.1, -0.05, 0, 0.05, 0.1], mults = [-2, -1, 0, 1, 2].map((k) => d.exit_multiple + k);
    const moic = (m, dl) => (B.stake * (m * B.ebitda[8] * (1 + dl) - B.debt_close[4] + B.cash[4])) / d.equity.amount;
    const grid = [[{ text: "Exit multiple", options: { bold: true } }, ...deltas.map((x) => ({ text: (x > 0 ? "+" : "") + Math.round(x * 100) + "%", options: { bold: true, align: "center" } }))],
      ...mults.map((m) => [{ text: m.toFixed(1) + "x", options: { bold: true } }, ...deltas.map((dl) => {
        const v = moic(m, dl);
        return { text: v.toFixed(1) + "x", options: { align: "center", fill: { color: v >= 3 ? P.accent : v >= 2 ? P.tint : "FFFFFF" }, color: v >= 3 ? "FFFFFF" : INK, bold: m === d.exit_multiple && dl === 0 } };
      })])];
    box(s, "Money multiple: exit multiple (down) vs FY2031 EBITDA change (across)", { x: 5.0, y: 1.2, w: 4.5, h: 0.5, fontSize: 12, bold: true, color: P.dark });
    s.addTable(grid, { x: 5.0, y: 1.75, w: 4.5, colW: [1.0, 0.7, 0.7, 0.7, 0.7, 0.7], fontSize: 12, color: INK, border: { type: "solid", pt: 0.5, color: LINE }, rowH: 0.44 });
    box(s, "Light shading: 2x or more. Strong colour: 3x or more.", { x: 5.0, y: 4.5, w: 4.5, h: 0.3, fontSize: 10, color: GREY });
  } else {
    // ===================================================================== lender: debt service
    section = "Credit analysis"; sec(section);
    const yi = [0, 1, 2, 3, 4], yl = yi.map((k) => FY(k + 4));
    s = slide("Content", `Cash flow covers debt service at least ${xx(B.min_dscr, 2)} every year`);
    s.addChart(pres.charts.BAR, [
      { name: "CFADS", labels: yl, values: B.cfads.map((v) => +v.toFixed(1)) },
      { name: "Debt service (interest + principal)", labels: yl, values: B.debt_service.map((v) => +v.toFixed(1)) }],
      Object.assign(chartBase(), { x: 0.5, y: 1.15, w: 5.9, h: 3.25, barDir: "col", barGapWidthPct: 60, chartColors: [P.accent, P.mid],
        showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", showLegend: true, legendPos: "t",
        valAxisHidden: true, valGridLine: { style: "none" } }));
    const dr = [["DSCR", ...B.dscr.map((v) => xx(v))]];
    s.addTable([[{ text: "", options: {} }, ...yl.map((y) => ({ text: y, options: { bold: true, align: "center" } }))],
      ...dr.map((r) => r.map((c, j) => ({ text: c, options: { bold: true, align: j ? "center" : "left", color: j && B.dscr[j - 1] < d.covenants.dscr ? RED : P.dark } })))],
      { x: 0.9, y: 4.4, w: 5.5, colW: [0.75, 0.95, 0.95, 0.95, 0.95, 0.95], fontSize: 11, border: { type: "solid", pt: 0.5, color: LINE }, rowH: 0.3 });
    stat(s, 6.8, 1.25, 2.7, xx(B.min_dscr), `Lowest base-case DSCR (covenant ${xx(d.covenants.dscr)})`, P.accent);
    stat(s, 6.8, 2.5, 2.7, pc(B.cfads_cushion, 0), "CFADS could fall this much before debt service is uncovered");
    stat(s, 6.8, 3.75, 2.7, xx(Math.min(...B.icr.filter((v) => v)), 1), "Lowest interest cover (EBITDA / interest)");
    s.addNotes("CFADS = EBITDA less tax paid, working capital increase and maintenance capex. Growth capex is funded by the loan.");

    // ===================================================================== lender: deleveraging
    s = slide("Content", `Net leverage peaks at ${xx(B.max_lev, 1)} and falls every year after`);
    s.addChart(pres.charts.LINE, [
      { name: "Base", labels: yl, values: B.net_lev.map((v) => +v.toFixed(2)) },
      { name: "Downside", labels: yl, values: R.down.net_lev.map((v) => +v.toFixed(2)) },
      { name: "Covenant maximum", labels: yl, values: yl.map(() => d.covenants.lev) }],
      Object.assign(chartBase(), { x: 0.5, y: 1.15, w: 5.9, h: 3.95, chartColors: [P.accent, RED, "9AA3AE"], lineSize: 2.5, lineDataSymbol: "circle", lineDataSymbolSize: 7,
        showValue: false, showLegend: true, legendPos: "t", valAxisLabelFormatCode: '0.0"x"', valAxisMinVal: Math.min(-1, Math.floor(Math.min(...B.net_lev))), showTitle: true, title: "Net debt / EBITDA" }));
    stat(s, 6.8, 1.25, 2.7, m1(B.debt_close[0]), "Total debt at end FY2027");
    stat(s, 6.8, 2.5, 2.7, m1(B.debt_close[4]), "Total debt at end FY2031");
    stat(s, 6.8, 3.75, 2.7, m1(B.cash[4]), "Cash at end FY2031 (base)");

    // ===================================================================== lender: stress test
    const D = R.down;
    const fails = D.dscr.map((v, i) => (v != null && v < d.covenants.dscr ? FY(i + 4) : null)).filter((x) => x);
    s = slide("Content", fails.length ? `Downside: DSCR dips below the covenant in ${fails.join(", ")}` : `Downside: EBITDA ${pc(1 - D.ebitda[8] / B.ebitda[8], 0)} lower and every covenant still holds`);
    const sc = ["base", "down", "up"], nm = { base: "Base", down: "Downside", up: "Upside" };
    const rows = [["", ...sc.map((k) => nm[k])],
      ["FY2031 EBITDA", ...sc.map((k) => m1(R[k].ebitda[8]))],
      ["Lowest DSCR", ...sc.map((k) => xx(R[k].min_dscr))],
      ["Peak net debt / EBITDA", ...sc.map((k) => xx(R[k].max_lev))],
      ["Lowest year-end cash", ...sc.map((k) => m1(R[k].min_cash))],
      ["DSCR covenant (" + xx(d.covenants.dscr) + ")", ...sc.map((k) => (R[k].dscr.every((v) => v == null || v >= d.covenants.dscr) ? "Pass" : "Breach"))],
      ["Leverage covenant (" + xx(d.covenants.lev) + ")", ...sc.map((k) => (R[k].max_lev <= d.covenants.lev ? "Pass" : "Breach"))]];
    s.addTable(rows.map((r, ri) => r.map((c, j) => ({ text: c, options: { bold: ri === 0 || j === 0, align: j ? "right" : "left",
      fill: { color: ri === 0 ? P.dark : "FFFFFF" }, color: ri === 0 ? "FFFFFF" : c === "Breach" ? RED : c === "Pass" ? GREEN : INK } }))),
      { x: 0.5, y: 1.2, w: 5.6, colW: [2.3, 1.1, 1.1, 1.1], fontSize: 12, border: { type: "solid", pt: 0.5, color: LINE }, rowH: 0.42 });
    const g = seg0.price.g, cs = d.cost_shock;
    const avg = (a) => a.reduce((x, y) => x + y, 0) / a.length;
    box(s, [
      { text: "What the downside assumes", options: { bold: true, color: RED, breakLine: true } },
      { text: `${seg0.util_label} about ${Math.round((avg(seg0.util.base) - avg(seg0.util.down)) * 100)} points lower`, options: { bullet: true, breakLine: true } },
      { text: seg0.price_label ? `${seg0.price_label.replace(/ \(\$\)/, "")}: ${pc(g.down, 1)} a year (base ${pc(g.base, 1)})` : `${d.segments[1].name} grows more slowly`, options: { bullet: true, breakLine: true } },
      { text: `Variable costs up ${(cs.down * 100).toFixed(1)} points`, options: { bullet: true, breakLine: true } },
      { text: `Result: FY2031 EBITDA ${pc(1 - D.ebitda[8] / B.ebitda[8], 0)} below base`, options: { bullet: true, bold: true } },
    ], { x: 6.4, y: 1.25, w: 3.1, h: 3.7, fontSize: 13, paraSpaceAfter: 4 });

    // ===================================================================== lender: security
    s = slide("Content", `Collateral covers total debt ${xx(B.asset_cover, 1)}`);
    s.addChart(pres.charts.BAR, [{ name: "$m", labels: ["Net PP&E (book)", "Receivables at 50%", "Total collateral", "Total debt"],
      values: [B.coll_ppe, B.coll_recv, B.collateral, B.debt_close[0]].map((v) => +v.toFixed(1)) }],
      Object.assign(chartBase(), { x: 0.5, y: 1.15, w: 5.4, h: 3.95, barDir: "col", chartColors: [P.mid, P.mid, P.accent, P.dark], invertedColors: [],
        showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", showLegend: false, valAxisHidden: true,
        valGridLine: { style: "none" }, showTitle: true, title: "Collateral vs total debt at end FY2027 ($m)" }));
    stat(s, 6.3, 1.25, 3.2, pc(B.ltv, 0), "Loan to value (total debt / collateral)", P.accent);
    box(s, [{ text: "Security package", options: { bold: true, color: P.dark, breakLine: true } }, { text: d.loan.security + "." }],
      { x: 6.3, y: 2.5, w: 3.2, h: 2.4, fontSize: 13 });
  }

  // ======================================================================= risks
  section = "Risks"; sec(section);
  s = slide("Content", "Key risks and how they are managed");
  const rk = [[{ text: "Risk", options: { bold: true, color: "FFFFFF", fill: { color: P.dark } } }, { text: "Mitigant", options: { bold: true, color: "FFFFFF", fill: { color: P.dark } } }],
    ...d.risks.map(([a, b], i) => [{ text: a, options: { bold: true, color: P.dark, fill: { color: P.tint } } }, { text: b, options: { color: INK } }])];
  s.addTable(rk, { x: 0.5, y: 1.2, w: 9.0, colW: [2.6, 6.4], fontSize: 13, border: { type: "solid", pt: 0.5, color: LINE }, rowH: 0.72, valign: "middle" });

  // ======================================================================= close
  section = "Summary"; sec(section);
  s = slide("Title");
  s.addText(isInv ? `${m0(d.equity.amount)} to reach ${seg0.units[8]} ${unitLbl.toLowerCase()}` : `${m0(d.loan.amount)} loan, covered ${xx(B.min_dscr, 1)} at worst`, { placeholder: "title" });
  s.addText(isInv ? `Base case: ${m0(B.ebitda[8])} EBITDA by FY2031 and a ${xx(B.moic, 1)} money multiple (${pc(B.irr, 0)} IRR).`
                  : `Net leverage peaks at ${xx(B.max_lev, 1)}, collateral covers debt ${xx(B.asset_cover, 1)}, and the loan amortises from cash flow.`, { placeholder: "body" });
  box(s, "Model, assumptions and scenarios: see the Excel workbook that comes with this deck.", { x: 0.6, y: 4.3, w: 8.8, h: 0.3, fontSize: 12, color: "FFFFFF" });
  box(s, "Prepared by Anshaj K as a portfolio case study. The company and all figures are fictional.", { x: 0.6, y: 4.65, w: 8.8, h: 0.3, fontSize: 11, color: "C9CED6", italic: true });

  return { pres, THEME };
}

(async () => {
  fs.mkdirSync("decks", { recursive: true });
  const files = fs.readdirSync("data").filter((f) => f.endsWith(".json") && !f.startsWith("_"));
  for (const f of files) {
    const d = JSON.parse(fs.readFileSync(path.join("data", f)));
    const { pres, THEME } = build(d);
    const out = `decks/${d.slug}.pptx`;
    await pres.writeFile({ fileName: out });
    if (applyTheme) await applyTheme(out, THEME);
    console.log("wrote", out);
  }
})();
