const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");

// Icon helper
async function iconToBase64Png(IconComponent, color, size = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(
    React.createElement(IconComponent, { color, size: String(size) })
  );
  const pngBuffer = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + pngBuffer.toString("base64");
}

// Color palette
const C = {
  emeraldDark:  "0A6B3D",
  emerald:      "14A05C",
  emeraldMid:   "1DB954",
  emeraldLight: "48C774",
  limeGreen:    "7ED348",
  navy:         "0D1B2A",
  navyMid:      "1A2D40",
  white:        "FFFFFF",
  offWhite:     "F4FBF7",
  gold:         "F5A623",
  amber:        "FFBF00",
  red:          "E53E3E",
  slate:        "64748B",
  lightSlate:   "CBD5E1",
  darkText:     "1A2D40",
  cardBg:       "E8F7EE",
  cardBg2:      "D4EDDA",
};

async function buildDeck() {
  const { FaLeaf, FaFlask, FaChartLine, FaRocket, FaGlobe, FaUsers, FaCog, FaDollarSign, FaIndustry, FaSeedling, FaCheckCircle, FaExclamationTriangle, FaLightbulb, FaHandshake, FaAtom, FaMicroscope, FaMapMarkerAlt, FaCalendarAlt, FaTrophy, FaArrowRight } = require("react-icons/fa");
  const { MdScience, MdAutoAwesome, MdBusinessCenter } = require("react-icons/md");

  let pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.title = "Sedyagri AI – Investor Pitch Deck";

  const makeShadow = () => ({ type: "outer", color: "000000", blur: 8, offset: 3, angle: 45, opacity: 0.12 });
  const makeCardShadow = () => ({ type: "outer", color: "000000", blur: 6, offset: 2, angle: 45, opacity: 0.10 });

  // ─────────────────────────────────────────────────────────────
  // SLIDE 1 – COVER
  // ─────────────────────────────────────────────────────────────
  {
    let sl = pres.addSlide();
    sl.background = { color: C.navy };

    // Emerald left panel
    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 4.8, h: 5.625, fill: { color: C.emeraldDark } });

    // Lime accent triangle suggestion via rectangle rotated — just a shape block
    sl.addShape(pres.shapes.RECTANGLE, { x: 4.5, y: 0, w: 0.6, h: 5.625, fill: { color: C.emerald, transparency: 60 } });

    // Leaf icon
    const leafIcon = await iconToBase64Png(FaLeaf, "#" + C.limeGreen, 512);
    sl.addImage({ data: leafIcon, x: 0.45, y: 0.4, w: 0.7, h: 0.7 });

    // Company label
    sl.addText("SEDYAGRI AI", {
      x: 1.2, y: 0.35, w: 3.3, h: 0.55,
      fontSize: 22, bold: true, color: C.limeGreen, fontFace: "Arial",
      charSpacing: 4, margin: 0
    });

    // Tagline
    sl.addText("AI-Powered Fine Chemical Intelligence\nfor Sustainable Industry", {
      x: 0.4, y: 1.1, w: 4.1, h: 1.0,
      fontSize: 16, color: C.white, fontFace: "Calibri",
      align: "left", valign: "top"
    });

    // Main headline
    sl.addText("Unlocking Nature's\nChemical Potential", {
      x: 0.35, y: 2.2, w: 4.2, h: 1.5,
      fontSize: 32, bold: true, color: C.white, fontFace: "Cambria",
      align: "left", valign: "middle"
    });

    // Subtitle
    sl.addText("Lab-as-a-Service (LaaS) platform bridging\nIndonesian SMEs to global green markets\nthrough AI-driven phytochemical analysis.", {
      x: 0.35, y: 3.8, w: 4.2, h: 1.2,
      fontSize: 12, color: C.lightSlate, fontFace: "Calibri",
      align: "left"
    });

    // Right side — 3 stat cards
    const stats = [
      { label: "Total Market", val: "$11.5B", sub: "Indonesian Cosmetics & Textiles" },
      { label: "Target Segment", val: "$1.8B", sub: "Eco-Friendly Natural Products" },
      { label: "SME Pipeline", val: "3,000+", sub: "Active Sustainable SMEs" },
    ];
    stats.forEach((s, i) => {
      const cx = 5.3, cy = 0.55 + i * 1.6;
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x: cx, y: cy, w: 4.3, h: 1.3,
        fill: { color: C.navyMid }, rectRadius: 0.08,
        shadow: makeCardShadow()
      });
      sl.addText(s.val, {
        x: cx + 0.25, y: cy + 0.08, w: 3.8, h: 0.65,
        fontSize: 30, bold: true, color: C.limeGreen, fontFace: "Cambria",
        align: "left", margin: 0
      });
      sl.addText(s.label.toUpperCase(), {
        x: cx + 0.25, y: cy + 0.7, w: 2.5, h: 0.25,
        fontSize: 9, bold: true, color: C.gold, fontFace: "Arial", charSpacing: 2, margin: 0
      });
      sl.addText(s.sub, {
        x: cx + 0.25, y: cy + 0.93, w: 3.8, h: 0.28,
        fontSize: 10, color: C.lightSlate, fontFace: "Calibri", margin: 0
      });
    });

    // Bottom bar
    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.3, w: 10, h: 0.325, fill: { color: C.emerald, transparency: 80 } });
    sl.addText("Confidential – For Investor Review Only  •  2026", {
      x: 0.4, y: 5.32, w: 9.2, h: 0.28,
      fontSize: 9, color: C.lightSlate, fontFace: "Calibri", align: "center", margin: 0
    });
  }

  // ─────────────────────────────────────────────────────────────
  // SLIDE 2 – THE PROBLEM
  // ─────────────────────────────────────────────────────────────
  {
    let sl = pres.addSlide();
    sl.background = { color: C.offWhite };

    // Header band
    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 1.0, fill: { color: C.emeraldDark } });
    sl.addText("THE PROBLEM", {
      x: 0.5, y: 0.05, w: 5, h: 0.45,
      fontSize: 10, bold: true, color: C.limeGreen, fontFace: "Arial", charSpacing: 4, margin: 0
    });
    sl.addText("Indonesian SMEs Are Locked Out of the Green Economy", {
      x: 0.5, y: 0.45, w: 9, h: 0.45,
      fontSize: 20, bold: true, color: C.white, fontFace: "Cambria", margin: 0
    });

    const problems = [
      {
        icon: await iconToBase64Png(FaExclamationTriangle, "#E53E3E", 256),
        stat: ">1,200",
        label: "Synthetic Chemicals Banned",
        desc: "EU REACH & K-REACH now restrict over 1,200 compounds used by Indonesian cosmetic & textile manufacturers, threatening export access."
      },
      {
        icon: await iconToBase64Png(FaIndustry, "#E53E3E", 256),
        stat: "70%",
        label: "SMEs Lack Compliance Data",
        desc: "The vast majority of natural-product SMEs have no access to phytochemical profiling or AI-assisted safety prediction tools."
      },
      {
        icon: await iconToBase64Png(FaFlask, "#E53E3E", 256),
        stat: "0.85 kg",
        label: "CO₂ Per Lab Sample",
        desc: "Traditional wet-lab screening is costly, slow, and carbon-intensive — a major barrier for artisanal batik and herbal cosmetic producers."
      },
    ];

    problems.forEach((p, i) => {
      const cx = 0.4 + i * 3.15, cy = 1.25;
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x: cx, y: cy, w: 2.9, h: 3.9,
        fill: { color: C.white }, rectRadius: 0.1, shadow: makeCardShadow()
      });
      sl.addImage({ data: p.icon, x: cx + 0.2, y: cy + 0.22, w: 0.55, h: 0.55 });
      sl.addText(p.stat, {
        x: cx + 0.15, y: cy + 0.85, w: 2.6, h: 0.75,
        fontSize: 38, bold: true, color: C.red, fontFace: "Cambria", margin: 0
      });
      sl.addText(p.label, {
        x: cx + 0.15, y: cy + 1.6, w: 2.6, h: 0.5,
        fontSize: 12, bold: true, color: C.darkText, fontFace: "Calibri", margin: 0
      });
      sl.addText(p.desc, {
        x: cx + 0.15, y: cy + 2.15, w: 2.6, h: 1.55,
        fontSize: 10, color: C.slate, fontFace: "Calibri", margin: 0
      });
    });

    // Bottom tag
    sl.addText("The global green chemistry market is growing — but Indonesian SMEs are being left behind.", {
      x: 0.4, y: 5.2, w: 9.2, h: 0.3,
      fontSize: 11, italic: true, color: C.emeraldDark, fontFace: "Calibri",
      align: "center", bold: true
    });
  }

  // ─────────────────────────────────────────────────────────────
  // SLIDE 3 – THE SOLUTION
  // ─────────────────────────────────────────────────────────────
  {
    let sl = pres.addSlide();
    sl.background = { color: C.navyMid };

    // Header
    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 1.0, fill: { color: C.emerald } });
    sl.addText("THE SOLUTION", {
      x: 0.5, y: 0.05, w: 5, h: 0.42,
      fontSize: 10, bold: true, color: C.navy, fontFace: "Arial", charSpacing: 4, margin: 0
    });
    sl.addText("Sedyagri AI: The Green Chemistry Intelligence Platform", {
      x: 0.5, y: 0.46, w: 9, h: 0.45,
      fontSize: 19, bold: true, color: C.white, fontFace: "Cambria", margin: 0
    });

    // Central description
    sl.addText("We combine AI-powered in-silico molecular prediction with physical lab partnerships to deliver fast, affordable, and compliant phytochemical analysis — directly to SME hands.", {
      x: 0.5, y: 1.1, w: 9, h: 0.65,
      fontSize: 12, color: C.lightSlate, fontFace: "Calibri", align: "center"
    });

    // 4 capability cards
    const caps = [
      { icon: await iconToBase64Png(FaAtom, "#" + C.limeGreen, 256), title: "In Silico Modeling", body: "RDKit + GPU cloud servers predict bioactivity, toxicity, and extraction yield before lab work begins." },
      { icon: await iconToBase64Png(FaMicroscope, "#" + C.limeGreen, 256), title: "LaaS Physical Testing", body: "Partnered with UGM Central Lab for extraction, phytochemical screening, and certificate issuance." },
      { icon: await iconToBase64Png(FaGlobe, "#" + C.limeGreen, 256), title: "Regulatory Intelligence", body: "Built-in compliance checker for EU REACH, K-REACH, and ZDHC — automating export certification prep." },
      { icon: await iconToBase64Png(FaHandshake, "#" + C.limeGreen, 256), title: "Additive Marketplace", body: "Curated B2B procurement of eco-grade additives with commission-based supplier partnerships." },
    ];
    caps.forEach((c, i) => {
      const cx = 0.35 + i * 2.35, cy = 2.0;
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x: cx, y: cy, w: 2.15, h: 3.1,
        fill: { color: C.navy }, rectRadius: 0.1, shadow: makeCardShadow()
      });
      sl.addImage({ data: c.icon, x: cx + 0.75, y: cy + 0.2, w: 0.65, h: 0.65 });
      sl.addText(c.title, {
        x: cx + 0.12, y: cy + 0.95, w: 1.95, h: 0.55,
        fontSize: 12, bold: true, color: C.limeGreen, fontFace: "Calibri",
        align: "center", margin: 0
      });
      sl.addText(c.body, {
        x: cx + 0.12, y: cy + 1.55, w: 1.95, h: 1.4,
        fontSize: 10, color: C.lightSlate, fontFace: "Calibri",
        align: "center", margin: 0
      });
    });

    // Bottom label
    sl.addText("One platform. From molecule to market.", {
      x: 0.4, y: 5.2, w: 9.2, h: 0.3,
      fontSize: 12, bold: true, color: C.emeraldLight, fontFace: "Cambria",
      align: "center"
    });
  }

  // ─────────────────────────────────────────────────────────────
  // SLIDE 4 – MARKET SIZING
  // ─────────────────────────────────────────────────────────────
  {
    let sl = pres.addSlide();
    sl.background = { color: C.offWhite };

    // Header
    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 1.0, fill: { color: C.emeraldDark } });
    sl.addText("MARKET OPPORTUNITY", {
      x: 0.5, y: 0.05, w: 5, h: 0.42,
      fontSize: 10, bold: true, color: C.limeGreen, fontFace: "Arial", charSpacing: 4, margin: 0
    });
    sl.addText("A Focused Entry into a Billion-Dollar Green Market", {
      x: 0.5, y: 0.46, w: 9, h: 0.45,
      fontSize: 19, bold: true, color: C.white, fontFace: "Cambria", margin: 0
    });

    // Funnel visualization - TAM SAM SOM
    const funnelLevels = [
      { label: "TAM", val: "$11.5B", desc: "Indonesian Cosmetics & Textile Manufacturing", color: C.emeraldDark, w: 8.8, x: 0.6 },
      { label: "SAM", val: "$1.8B", desc: "Eco-Friendly & Natural Product Segment (15–18%)", color: C.emerald, w: 6.4, x: 1.8 },
      { label: "SOM", val: "$2.4M", desc: "500–600 Central Java & Yogyakarta SMEs • 2026–2028", color: C.limeGreen, w: 4.0, x: 3.0 },
    ];

    funnelLevels.forEach((f, i) => {
      const cy = 1.15 + i * 1.3;
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x: f.x, y: cy, w: f.w, h: 1.05,
        fill: { color: f.color }, rectRadius: 0.06
      });
      sl.addText(f.label, {
        x: f.x + 0.18, y: cy + 0.1, w: 0.9, h: 0.42,
        fontSize: 16, bold: true, color: C.white, fontFace: "Cambria", margin: 0
      });
      sl.addText(f.val, {
        x: f.x + 1.1, y: cy + 0.05, w: 2.2, h: 0.55,
        fontSize: 30, bold: true, color: C.white, fontFace: "Cambria", margin: 0
      });
      sl.addText(f.desc, {
        x: f.x + 0.18, y: cy + 0.62, w: f.w - 0.35, h: 0.35,
        fontSize: 10, color: f.label === "SOM" ? C.navyMid : C.offWhite, fontFace: "Calibri", margin: 0
      });
    });

    // Side insight box
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: 0.4, y: 4.1, w: 9.2, h: 1.2,
      fill: { color: C.white }, rectRadius: 0.08, shadow: makeCardShadow()
    });
    sl.addText("Why $2.4M SOM is Achievable:", {
      x: 0.65, y: 4.17, w: 3.5, h: 0.35,
      fontSize: 11, bold: true, color: C.emeraldDark, fontFace: "Calibri", margin: 0
    });
    const bullets = [
      "3,000+ active SMEs in herbal cosmetics & eco-textile clusters across Central Java, Yogyakarta, and West Java",
      "500–600 SME target clients × $4,000 avg annual spend = $2.0–2.4M captured market within first 3 operating years"
    ];
    sl.addText(bullets.map(b => ({ text: b, options: { bullet: true, breakLine: true } })).concat([]), {
      x: 0.65, y: 4.5, w: 8.7, h: 0.7,
      fontSize: 10, color: C.darkText, fontFace: "Calibri"
    });
  }

  // ─────────────────────────────────────────────────────────────
  // SLIDE 5 – BUSINESS MODEL
  // ─────────────────────────────────────────────────────────────
  {
    let sl = pres.addSlide();
    sl.background = { color: C.navyMid };

    // Header
    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 1.0, fill: { color: C.emerald } });
    sl.addText("BUSINESS MODEL", {
      x: 0.5, y: 0.05, w: 5, h: 0.42,
      fontSize: 10, bold: true, color: C.navy, fontFace: "Arial", charSpacing: 4, margin: 0
    });
    sl.addText("Hybrid B2B Monetization — Intelligence Embedded in Every Transaction", {
      x: 0.5, y: 0.46, w: 9, h: 0.45,
      fontSize: 18, bold: true, color: C.white, fontFace: "Cambria", margin: 0
    });

    // Revenue streams
    const streams = [
      { icon: await iconToBase64Png(FaFlask, "#" + C.limeGreen, 256), title: "LaaS Testing Fee", val: "$100–$160", sub: "Per sample | AI insights report included" },
      { icon: await iconToBase64Png(FaDollarSign, "#" + C.gold, 256), title: "Procurement Commission", val: "10%", sub: "On all additive orders via marketplace" },
      { icon: await iconToBase64Png(FaCog, "#" + C.limeGreen, 256), title: "SaaS Subscription", val: "$50/mo", sub: "Mid-tier: unlimited formula database access" },
    ];
    streams.forEach((s, i) => {
      const cx = 0.38 + i * 3.12, cy = 1.15;
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x: cx, y: cy, w: 2.9, h: 1.85,
        fill: { color: C.navy }, rectRadius: 0.1, shadow: makeCardShadow()
      });
      sl.addImage({ data: s.icon, x: cx + 0.18, y: cy + 0.18, w: 0.55, h: 0.55 });
      sl.addText(s.val, {
        x: cx + 0.8, y: cy + 0.15, w: 2.0, h: 0.55,
        fontSize: 24, bold: true, color: C.limeGreen, fontFace: "Cambria", margin: 0
      });
      sl.addText(s.title, {
        x: cx + 0.18, y: cy + 0.82, w: 2.6, h: 0.38,
        fontSize: 12, bold: true, color: C.white, fontFace: "Calibri", margin: 0
      });
      sl.addText(s.sub, {
        x: cx + 0.18, y: cy + 1.2, w: 2.6, h: 0.55,
        fontSize: 10, color: C.lightSlate, fontFace: "Calibri", margin: 0
      });
    });

    // Unit economics table
    sl.addText("UNIT ECONOMICS — PER SAMPLE", {
      x: 0.4, y: 3.15, w: 5, h: 0.3,
      fontSize: 10, bold: true, color: C.gold, fontFace: "Arial", charSpacing: 2, margin: 0
    });

    const unitRows = [
      [{ text: "Component", options: { bold: true, color: C.limeGreen } }, { text: "Amount (USD)", options: { bold: true, color: C.limeGreen } }, { text: "Notes", options: { bold: true, color: C.limeGreen } }],
      ["SME Retail Price", "$130.00", "Standard Package + AI Extract Prediction"],
      ["– Physical Lab Cost (UGM)", "($52.00)", "Extraction & microscopy outsourced"],
      ["– Cloud / AI Processing", "($10.00)", "In silico modeling & server runtime"],
      ["– Documentation & Support", "($3.00)", "Certificate + sample handling"],
      [{ text: "Gross Profit per Sample", options: { bold: true, color: C.limeGreen } }, { text: "$65.00  (50%)", options: { bold: true, color: C.limeGreen } }, { text: "Net retained margin", options: { bold: true, color: C.limeGreen } }],
    ];

    sl.addTable(unitRows, {
      x: 0.4, y: 3.48, w: 9.2, h: 1.95,
      fontSize: 10, fontFace: "Calibri",
      border: { pt: 0.5, color: "1A3A25" },
      fill: { color: C.navy },
      color: C.lightSlate,
      rowH: 0.3,
    });
  }

  // ─────────────────────────────────────────────────────────────
  // SLIDE 6 – FINANCIAL PROJECTIONS
  // ─────────────────────────────────────────────────────────────
  {
    let sl = pres.addSlide();
    sl.background = { color: C.offWhite };

    // Header
    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 1.0, fill: { color: C.emeraldDark } });
    sl.addText("FINANCIAL PROJECTIONS", {
      x: 0.5, y: 0.05, w: 6, h: 0.42,
      fontSize: 10, bold: true, color: C.limeGreen, fontFace: "Arial", charSpacing: 4, margin: 0
    });
    sl.addText("Path to $390K Net Profit by 2030 — Sample-Driven Growth", {
      x: 0.5, y: 0.46, w: 9, h: 0.45,
      fontSize: 18, bold: true, color: C.white, fontFace: "Cambria", margin: 0
    });

    // Revenue bar chart
    sl.addChart(pres.charts.BAR, [
      { name: "Gross Revenue", labels: ["2026 (H2)", "2027", "2028", "2029", "2030"], values: [7800, 35100, 93600, 243750, 598000] },
      { name: "Net Profit", labels: ["2026 (H2)", "2027", "2028", "2029", "2030"], values: [2925, 20800, 55900, 152750, 390000] },
    ], {
      x: 0.4, y: 1.05, w: 5.8, h: 3.6,
      barDir: "col",
      barGrouping: "clustered",
      chartColors: [C.emerald, C.limeGreen],
      chartArea: { fill: { color: C.white }, roundedCorners: true },
      catAxisLabelColor: C.slate,
      valAxisLabelColor: C.slate,
      valGridLine: { color: "E2E8F0", size: 0.5 },
      catGridLine: { style: "none" },
      showValue: false,
      showLegend: true,
      legendPos: "b",
      legendFontSize: 10,
      legendColor: C.darkText,
      dataLabelColor: C.darkText,
      showTitle: false,
    });

    // Key metrics column
    const kpis = [
      { label: "2026 Net Profit", val: "$2,925", color: C.emeraldMid },
      { label: "2027 Net Profit", val: "$20,800", color: C.emeraldMid },
      { label: "2028 Net Profit", val: "$55,900", color: C.emeraldMid },
      { label: "2029 Net Profit", val: "$152,750", color: C.gold },
      { label: "2030 Net Profit", val: "$390,000", color: C.gold },
    ];
    kpis.forEach((k, i) => {
      const cy = 1.12 + i * 0.7;
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x: 6.5, y: cy, w: 3.1, h: 0.58,
        fill: { color: C.white }, rectRadius: 0.06, shadow: makeCardShadow()
      });
      sl.addText(k.val, {
        x: 6.65, y: cy + 0.04, w: 1.6, h: 0.42,
        fontSize: 20, bold: true, color: k.color, fontFace: "Cambria", margin: 0
      });
      sl.addText(k.label, {
        x: 8.25, y: cy + 0.12, w: 1.25, h: 0.35,
        fontSize: 9, color: C.slate, fontFace: "Calibri", margin: 0
      });
    });

    // Sample growth note
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: 0.4, y: 4.78, w: 9.2, h: 0.65,
      fill: { color: C.cardBg }, rectRadius: 0.07
    });
    sl.addText("Sample volume grows from 60 (H2 2026) → 3,500 (2030). Operating cost stays lean at 35–40% via university lab partnerships and cloud AI infrastructure.", {
      x: 0.6, y: 4.85, w: 8.8, h: 0.5,
      fontSize: 10, color: C.emeraldDark, fontFace: "Calibri", align: "center"
    });
  }

  // ─────────────────────────────────────────────────────────────
  // SLIDE 7 – GO-TO-MARKET & ROADMAP
  // ─────────────────────────────────────────────────────────────
  {
    let sl = pres.addSlide();
    sl.background = { color: C.navyMid };

    // Header
    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 1.0, fill: { color: C.emerald } });
    sl.addText("EXECUTION STRATEGY", {
      x: 0.5, y: 0.05, w: 5, h: 0.42,
      fontSize: 10, bold: true, color: C.navy, fontFace: "Arial", charSpacing: 4, margin: 0
    });
    sl.addText("Go-To-Market & 12-Month Product Roadmap", {
      x: 0.5, y: 0.46, w: 9, h: 0.45,
      fontSize: 19, bold: true, color: C.white, fontFace: "Cambria", margin: 0
    });

    // GTM strategies
    const gtm = [
      { icon: await iconToBase64Png(FaUsers, "#" + C.limeGreen, 256), title: "Regulatory Education Campaigns", body: "Direct B2B outreach to batik hubs and cosmetics incubators; we penetrate the market by educating owners on K-REACH/ZDHC export compliance risks." },
      { icon: await iconToBase64Png(FaHandshake, "#" + C.gold, 256), title: "University Asset Sharing", body: "Partner with UGM and regional labs to provide physical extraction capacity — Sedyagri serves as the AI digital layer, eliminating need for brick-and-mortar infrastructure." },
    ];
    gtm.forEach((g, i) => {
      const cx = 0.38 + i * 4.85, cy = 1.15;
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x: cx, y: cy, w: 4.55, h: 1.55,
        fill: { color: C.navy }, rectRadius: 0.1, shadow: makeCardShadow()
      });
      sl.addImage({ data: g.icon, x: cx + 0.2, y: cy + 0.2, w: 0.55, h: 0.55 });
      sl.addText(g.title, {
        x: cx + 0.85, y: cy + 0.15, w: 3.5, h: 0.45,
        fontSize: 12, bold: true, color: C.limeGreen, fontFace: "Calibri", margin: 0
      });
      sl.addText(g.body, {
        x: cx + 0.2, y: cy + 0.75, w: 4.2, h: 0.72,
        fontSize: 10, color: C.lightSlate, fontFace: "Calibri", margin: 0
      });
    });

    // Roadmap timeline
    sl.addText("12-MONTH MILESTONE ROADMAP", {
      x: 0.4, y: 2.82, w: 6, h: 0.3,
      fontSize: 10, bold: true, color: C.gold, fontFace: "Arial", charSpacing: 2, margin: 0
    });

    // Timeline track
    sl.addShape(pres.shapes.RECTANGLE, { x: 0.38, y: 3.42, w: 9.24, h: 0.08, fill: { color: C.emerald } });

    const phases = [
      { phase: "Phase 1", date: "Jul–Aug 2026", title: "MVP & Lab SLA", bullets: ["Integrate RDKit API", "Sign UGM SLA"] },
      { phase: "Phase 2", date: "Sep–Oct 2026", title: "Alpha Testing", bullets: ["20 pilot SME samples", "Calibrate AI models"] },
      { phase: "Phase 3", date: "Nov–Dec 2026", title: "Platform Launch", bullets: ["Full app rollout", "PDF certificate printing"] },
      { phase: "Phase 4", date: "Jan–Mar 2027", title: "Monetization", bullets: ["Marketplace launch", "Target: 50 active SMEs"] },
    ];
    phases.forEach((p, i) => {
      const cx = 0.38 + i * 2.32;
      // dot
      sl.addShape(pres.shapes.OVAL, { x: cx + 0.9, y: 3.3, w: 0.25, h: 0.25, fill: { color: C.limeGreen } });
      // phase box
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x: cx + 0.15, y: 3.65, w: 2.05, h: 1.75,
        fill: { color: C.navy }, rectRadius: 0.08, shadow: makeCardShadow()
      });
      sl.addText(p.phase.toUpperCase(), {
        x: cx + 0.22, y: 3.7, w: 1.92, h: 0.28,
        fontSize: 8, bold: true, color: C.limeGreen, fontFace: "Arial", charSpacing: 1, align: "center", margin: 0
      });
      sl.addText(p.date, {
        x: cx + 0.22, y: 3.97, w: 1.92, h: 0.25,
        fontSize: 9, color: C.gold, fontFace: "Calibri", align: "center", margin: 0
      });
      sl.addText(p.title, {
        x: cx + 0.22, y: 4.2, w: 1.92, h: 0.32,
        fontSize: 11, bold: true, color: C.white, fontFace: "Calibri", align: "center", margin: 0
      });
      sl.addText(p.bullets.map(b => ({ text: b, options: { bullet: true, breakLine: true } })), {
        x: cx + 0.22, y: 4.52, w: 1.88, h: 0.82,
        fontSize: 9, color: C.lightSlate, fontFace: "Calibri"
      });
    });
  }

  // ─────────────────────────────────────────────────────────────
  // SLIDE 8 – CLOSING / ASK
  // ─────────────────────────────────────────────────────────────
  {
    let sl = pres.addSlide();
    sl.background = { color: C.navy };

    // Full emerald left panel
    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 5.1, h: 5.625, fill: { color: C.emeraldDark } });
    sl.addShape(pres.shapes.RECTANGLE, { x: 4.8, y: 0, w: 0.5, h: 5.625, fill: { color: C.emerald, transparency: 70 } });

    // Left content
    const seedIcon = await iconToBase64Png(FaSeedling, "#" + C.limeGreen, 512);
    sl.addImage({ data: seedIcon, x: 0.38, y: 0.35, w: 0.7, h: 0.7 });
    sl.addText("SEDYAGRI AI", {
      x: 1.15, y: 0.38, w: 3.7, h: 0.5,
      fontSize: 20, bold: true, color: C.limeGreen, fontFace: "Arial",
      charSpacing: 3, margin: 0
    });
    sl.addText("Join Us in Building\nthe Green Chemistry\nInfrastructure of\nSoutheast Asia.", {
      x: 0.38, y: 1.1, w: 4.5, h: 2.3,
      fontSize: 26, bold: true, color: C.white, fontFace: "Cambria"
    });
    sl.addText("We are raising a pre-seed round to expand our university lab network, build out the AI pipeline, and onboard our first 500 SME clients across Indonesia's most dynamic green manufacturing clusters.", {
      x: 0.38, y: 3.55, w: 4.45, h: 1.35,
      fontSize: 11, color: C.lightSlate, fontFace: "Calibri"
    });

    // Right content — key reasons to invest
    sl.addText("WHY INVEST NOW", {
      x: 5.5, y: 0.45, w: 4.1, h: 0.3,
      fontSize: 10, bold: true, color: C.gold, fontFace: "Arial", charSpacing: 3, margin: 0
    });

    const reasons = [
      { icon: await iconToBase64Png(FaChartLine, "#" + C.limeGreen, 256), pt: "Explosive market tailwinds from global green regulation (REACH, ZDHC, ESG mandates)" },
      { icon: await iconToBase64Png(FaRocket, "#" + C.limeGreen, 256), pt: "Asset-light model: no brick-and-mortar lab. University partnerships reduce CapEx to near zero" },
      { icon: await iconToBase64Png(FaTrophy, "#" + C.gold, 256), pt: "First-mover advantage in AI-assisted green chemistry for Indonesian SMEs" },
      { icon: await iconToBase64Png(FaMapMarkerAlt, "#" + C.limeGreen, 256), pt: "Deep local roots in Central Java's batik & herbal cosmetics clusters — 3,000+ target SMEs" },
    ];
    reasons.forEach((r, i) => {
      const cy = 0.88 + i * 1.1;
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, {
        x: 5.38, y: cy, w: 4.25, h: 0.95,
        fill: { color: C.navyMid }, rectRadius: 0.08, shadow: makeCardShadow()
      });
      sl.addImage({ data: r.icon, x: 5.52, y: cy + 0.2, w: 0.45, h: 0.45 });
      sl.addText(r.pt, {
        x: 6.08, y: cy + 0.1, w: 3.42, h: 0.75,
        fontSize: 10, color: C.lightSlate, fontFace: "Calibri", margin: 0
      });
    });

    // Contact bar
    sl.addShape(pres.shapes.RECTANGLE, { x: 5.38, y: 5.05, w: 4.25, h: 0.45, fill: { color: C.emerald } });
    sl.addText("sedyagriai.com  •  hello@sedyagriai.com  •  Semarang, Indonesia", {
      x: 5.4, y: 5.1, w: 4.2, h: 0.3,
      fontSize: 9, color: C.white, fontFace: "Calibri", align: "center", margin: 0
    });

    // Bottom bar
    sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.3, w: 5.1, h: 0.325, fill: { color: C.emerald, transparency: 60 } });
    sl.addText("Confidential – For Investor Review  •  2026", {
      x: 0.2, y: 5.33, w: 4.7, h: 0.25,
      fontSize: 9, color: C.white, fontFace: "Calibri", align: "center", margin: 0
    });
  }

  await pres.writeFile({ fileName: "/home/claude/Sedyagri_AI_Pitch_Deck.pptx" });
  console.log("Done!");
}

buildDeck().catch(console.error);
