const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign, SimpleField, PageBreak, LevelFormat,
  TabStopType, TabStopPosition, UnderlineType
} = require('docx');
const fs = require('fs');

// ── COLORS ────────────────────────────────────────────────────────────────────
const DARK_BLUE   = "1B2A4A";
const MED_BLUE    = "2D5BE3";
const LIGHT_BLUE  = "D6E4FF";
const RED         = "C0392B";
const ORANGE      = "E67E22";
const GREEN       = "1A6B3A";
const LIGHT_GREEN = "D5F5E3";
const LIGHT_RED   = "FFD5D0";
const LIGHT_AMBER = "FFF3CD";
const LIGHT_GRAY  = "F5F6FA";
const MID_GRAY    = "D0D3DC";
const WHITE       = "FFFFFF";

// ── HELPERS ───────────────────────────────────────────────────────────────────
const border = (color = MID_GRAY) => ({ style: BorderStyle.SINGLE, size: 1, color });
const borders = (color = MID_GRAY) => ({ top: border(color), bottom: border(color), left: border(color), right: border(color) });
const noBorder = () => ({ style: BorderStyle.NIL, size: 0, color: WHITE });
const noBorders = () => ({ top: noBorder(), bottom: noBorder(), left: noBorder(), right: noBorder() });
const cellMargins = { top: 100, bottom: 100, left: 150, right: 150 };

function run(text, opts = {}) {
  return new TextRun({
    text, font: "Arial",
    size: opts.size || 22,
    bold: opts.bold || false,
    italics: opts.italics || false,
    color: opts.color || "1A1A2E",
    underline: opts.underline ? { type: UnderlineType.SINGLE } : undefined,
  });
}

function para(children, opts = {}) {
  return new Paragraph({
    children: Array.isArray(children) ? children : [children],
    alignment: opts.align || AlignmentType.LEFT,
    spacing: { before: opts.before ?? 80, after: opts.after ?? 80, line: opts.line || 276 },
    indent: opts.indent ? { left: opts.indent } : undefined,
    heading: opts.heading || undefined,
    numbering: opts.numbering || undefined,
    border: opts.borderBottom ? {
      bottom: { style: BorderStyle.SINGLE, size: 8, color: MED_BLUE, space: 4 }
    } : undefined,
  });
}

function heading1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    children: [new TextRun({ text, font: "Arial", size: 36, bold: true, color: DARK_BLUE })],
    spacing: { before: 360, after: 160 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: MED_BLUE, space: 4 } },
  });
}

function heading2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    children: [new TextRun({ text, font: "Arial", size: 28, bold: true, color: MED_BLUE })],
    spacing: { before: 280, after: 120 },
  });
}

function heading3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    children: [new TextRun({ text, font: "Arial", size: 24, bold: true, color: DARK_BLUE })],
    spacing: { before: 200, after: 80 },
  });
}

function bullet(text, bold_prefix = null) {
  const children = bold_prefix
    ? [new TextRun({ text: bold_prefix + " ", font: "Arial", size: 22, bold: true, color: "1A1A2E" }),
       new TextRun({ text, font: "Arial", size: 22, color: "1A1A2E" })]
    : [new TextRun({ text, font: "Arial", size: 22, color: "1A1A2E" })];
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    children,
    spacing: { before: 40, after: 40 },
  });
}

function cell(text, opts = {}) {
  const textColor = opts.textColor || "1A1A2E";
  return new TableCell({
    width: { size: opts.width || 2340, type: WidthType.DXA },
    borders: opts.noBorder ? noBorders() : borders(opts.borderColor || MID_GRAY),
    shading: { fill: opts.fill || WHITE, type: ShadingType.CLEAR },
    margins: cellMargins,
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({
      alignment: opts.center ? AlignmentType.CENTER : AlignmentType.LEFT,
      spacing: { before: 0, after: 0 },
      children: [new TextRun({
        text: String(text),
        font: "Arial",
        size: opts.size || 20,
        bold: opts.bold || false,
        color: textColor,
      })],
    })],
  });
}

function hdrCell(text, width = 2340, fill = DARK_BLUE) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    borders: borders(DARK_BLUE),
    shading: { fill, type: ShadingType.CLEAR },
    margins: cellMargins,
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 0 },
      children: [new TextRun({ text, font: "Arial", size: 20, bold: true, color: WHITE })],
    })],
  });
}

function spacer(pts = 120) {
  return new Paragraph({ children: [new TextRun("")], spacing: { before: pts, after: pts } });
}

function kpiTable(kpis) {
  // kpis: [{label, value, sub, fill, textColor}]
  const cellW = 2100;
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: kpis.map(() => cellW),
    rows: [
      new TableRow({
        children: kpis.map(k => new TableCell({
          width: { size: cellW, type: WidthType.DXA },
          borders: noBorders(),
          shading: { fill: k.fill, type: ShadingType.CLEAR },
          margins: { top: 160, bottom: 40, left: 200, right: 200 },
          children: [new Paragraph({
            spacing: { before: 0, after: 0 },
            children: [new TextRun({ text: k.label, font: "Arial", size: 16, bold: true, color: "DDDDDD" })],
          })],
        })),
      }),
      new TableRow({
        children: kpis.map(k => new TableCell({
          width: { size: cellW, type: WidthType.DXA },
          borders: noBorders(),
          shading: { fill: k.fill, type: ShadingType.CLEAR },
          margins: { top: 0, bottom: 0, left: 200, right: 200 },
          children: [new Paragraph({
            spacing: { before: 0, after: 0 },
            children: [new TextRun({ text: k.value, font: "Arial", size: 48, bold: true, color: WHITE })],
          })],
        })),
      }),
      new TableRow({
        children: kpis.map(k => new TableCell({
          width: { size: cellW, type: WidthType.DXA },
          borders: noBorders(),
          shading: { fill: k.fill, type: ShadingType.CLEAR },
          margins: { top: 40, bottom: 160, left: 200, right: 200 },
          children: [new Paragraph({
            spacing: { before: 0, after: 0 },
            children: [new TextRun({ text: k.sub, font: "Arial", size: 18, color: "DDDDDD" })],
          })],
        })),
      }),
    ],
  });
}

// ── DOCUMENT ──────────────────────────────────────────────────────────────────
const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "\u2022",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      },
      {
        reference: "numbers",
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: "%1.",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      },
    ],
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22, color: "1A1A2E" } } },
    paragraphStyles: [
      {
        id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 36, bold: true, font: "Arial", color: DARK_BLUE },
        paragraph: { spacing: { before: 360, after: 160 }, outlineLevel: 0 },
      },
      {
        id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: MED_BLUE },
        paragraph: { spacing: { before: 280, after: 120 }, outlineLevel: 1 },
      },
      {
        id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: "Arial", color: DARK_BLUE },
        paragraph: { spacing: { before: 200, after: 80 }, outlineLevel: 2 },
      },
    ],
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 },
      },
    },
    headers: {
      default: new Header({
        children: [
          new Table({
            width: { size: 10080, type: WidthType.DXA },
            columnWidths: [7200, 2880],
            rows: [new TableRow({
              children: [
                new TableCell({
                  width: { size: 7200, type: WidthType.DXA },
                  borders: { ...noBorders(), bottom: border(MED_BLUE) },
                  margins: { bottom: 80 },
                  children: [new Paragraph({
                    children: [new TextRun({ text: "Customer Retention & Churn Analysis  |  SaaS Analytics Report", font: "Arial", size: 18, bold: true, color: DARK_BLUE })],
                    spacing: { before: 0, after: 0 },
                  })],
                }),
                new TableCell({
                  width: { size: 2880, type: WidthType.DXA },
                  borders: { ...noBorders(), bottom: border(MED_BLUE) },
                  margins: { bottom: 80 },
                  children: [new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    children: [new TextRun({ text: "Jan 2023 \u2013 Dec 2024", font: "Arial", size: 18, color: "6B7280" })],
                    spacing: { before: 0, after: 0 },
                  })],
                }),
              ],
            })],
          }),
        ],
      }),
    },
    footers: {
      default: new Footer({
        children: [
          new Table({
            width: { size: 10080, type: WidthType.DXA },
            columnWidths: [7200, 2880],
            rows: [new TableRow({
              children: [
                new TableCell({
                  width: { size: 7200, type: WidthType.DXA },
                  borders: { ...noBorders(), top: border(MID_GRAY) },
                  margins: { top: 80 },
                  children: [new Paragraph({
                    children: [new TextRun({ text: "Confidential \u2014 Internal Use Only", font: "Arial", size: 16, color: "6B7280", italics: true })],
                    spacing: { before: 0, after: 0 },
                  })],
                }),
                new TableCell({
                  width: { size: 2880, type: WidthType.DXA },
                  borders: { ...noBorders(), top: border(MID_GRAY) },
                  margins: { top: 80 },
                  children: [new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    children: [
                      new TextRun({ text: "Page ", font: "Arial", size: 16, color: "6B7280" }),
                      new SimpleField({ instr: "PAGE", cachedValue: "1", children: [new TextRun({ text: "1", font: "Arial", size: 16, color: "6B7280" })] }),
                    ],
                    spacing: { before: 0, after: 0 },
                  })],
                }),
              ],
            })],
          }),
        ],
      }),
    },
    children: [

      // ── COVER ───────────────────────────────────────────────────────────────
      spacer(720),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 0 },
        children: [new TextRun({ text: "\uD83D\uDCCA", font: "Arial", size: 96 })],
      }),
      spacer(120),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 120 },
        children: [new TextRun({ text: "Customer Retention &", font: "Arial", size: 72, bold: true, color: DARK_BLUE })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 240 },
        children: [new TextRun({ text: "Churn Analysis Report", font: "Arial", size: 72, bold: true, color: MED_BLUE })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 80 },
        children: [new TextRun({ text: "SaaS Subscription Analytics  |  Jan 2023 \u2013 Dec 2024", font: "Arial", size: 26, color: "6B7280" })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 600 },
        children: [new TextRun({ text: "500 Customers  |  4 Plans  |  4 Regions", font: "Arial", size: 22, color: "6B7280" })],
      }),
      // Cover divider line
      new Paragraph({
        border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: MED_BLUE, space: 1 } },
        spacing: { before: 0, after: 0 },
        children: [new TextRun("")],
      }),
      spacer(240),
      // Cover meta table
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2340, 2340, 2340, 2340],
        rows: [new TableRow({
          children: [
            new TableCell({
              width: { size: 2340, type: WidthType.DXA }, borders: noBorders(),
              shading: { fill: LIGHT_BLUE, type: ShadingType.CLEAR },
              margins: { top: 160, bottom: 160, left: 180, right: 180 },
              children: [
                new Paragraph({ spacing: { before: 0, after: 20 }, children: [new TextRun({ text: "ANALYSIS TYPE", font: "Arial", size: 16, bold: true, color: DARK_BLUE })] }),
                new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Retention & Churn", font: "Arial", size: 20, color: "1A1A2E" })] }),
              ],
            }),
            new TableCell({
              width: { size: 2340, type: WidthType.DXA }, borders: noBorders(),
              shading: { fill: LIGHT_BLUE, type: ShadingType.CLEAR },
              margins: { top: 160, bottom: 160, left: 180, right: 180 },
              children: [
                new Paragraph({ spacing: { before: 0, after: 20 }, children: [new TextRun({ text: "PERIOD", font: "Arial", size: 16, bold: true, color: DARK_BLUE })] }),
                new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Jan 2023 \u2013 Dec 2024", font: "Arial", size: 20, color: "1A1A2E" })] }),
              ],
            }),
            new TableCell({
              width: { size: 2340, type: WidthType.DXA }, borders: noBorders(),
              shading: { fill: LIGHT_BLUE, type: ShadingType.CLEAR },
              margins: { top: 160, bottom: 160, left: 180, right: 180 },
              children: [
                new Paragraph({ spacing: { before: 0, after: 20 }, children: [new TextRun({ text: "DATASET", font: "Arial", size: 16, bold: true, color: DARK_BLUE })] }),
                new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "500 Customers", font: "Arial", size: 20, color: "1A1A2E" })] }),
              ],
            }),
            new TableCell({
              width: { size: 2340, type: WidthType.DXA }, borders: noBorders(),
              shading: { fill: LIGHT_BLUE, type: ShadingType.CLEAR },
              margins: { top: 160, bottom: 160, left: 180, right: 180 },
              children: [
                new Paragraph({ spacing: { before: 0, after: 20 }, children: [new TextRun({ text: "TOOLS USED", font: "Arial", size: 16, bold: true, color: DARK_BLUE })] }),
                new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Python + Excel", font: "Arial", size: 20, color: "1A1A2E" })] }),
              ],
            }),
          ],
        })],
      }),

      // Page break
      new Paragraph({ children: [new PageBreak()], spacing: { before: 0, after: 0 } }),

      // ── SECTION 1: EXECUTIVE SUMMARY ─────────────────────────────────────
      heading1("1. Executive Summary"),
      para([
        run("This report presents a comprehensive retention and churn analysis for a SaaS subscription business covering January 2023 through December 2024. The analysis spans ", { size: 22 }),
        run("500 customers", { bold: true, size: 22 }),
        run(" across four subscription plans and four global regions, providing actionable intelligence to reduce churn and maximise customer lifetime value.", { size: 22 }),
      ], { after: 160 }),

      spacer(80),

      // KPI cards
      kpiTable([
        { label: "OVERALL CHURN RATE", value: "22.8%", sub: "114 of 500 customers lost", fill: "C0392B" },
        { label: "ACTIVE MRR", value: "$57,364", sub: "386 paying customers", fill: MED_BLUE },
        { label: "MRR LOST TO CHURN", value: "$7,746", sub: "Monthly revenue at risk", fill: "8E1A0E" },
        { label: "AVG CUSTOMER LTV", value: "$1,519", sub: "Across all customers", fill: "1A6B3A" },
      ]),

      spacer(200),

      heading2("Key Headline Findings"),
      bullet("Starter plan customers churn at 35.7% — nearly 9\u00D7 the Enterprise churn rate of 4.1%.", "Plan Gap:"),
      bullet("Three reasons — competitor switching (21.9%), feature gaps (20.2%), and price (20.2%) — drive 63% of all churns.", "Churn Causes:"),
      bullet("Churned customers average only 8.2 logins/month vs. 18.9 for active customers — a powerful early-warning signal.", "Engagement Drop:"),
      bullet("Enterprise customers generate 19\u00D7 the LTV of Starter customers ($6,306 vs. $324).", "LTV Spread:"),
      bullet("Churn volume accelerated in Q4 2024, with December recording 26 churns — the highest single month.", "Trend Alert:"),

      // Page break
      new Paragraph({ children: [new PageBreak()], spacing: { before: 0, after: 0 } }),

      // ── SECTION 2: DATASET ────────────────────────────────────────────────
      heading1("2. Dataset Overview"),
      para([run("The dataset contains 500 synthetic SaaS customer records generated with controlled statistical distributions that mirror real-world subscription business patterns. All data was produced using Python (NumPy/Pandas, seed = 42) for full reproducibility.", { size: 22 })], { after: 120 }),

      heading2("2.1 Customer Attribute Schema"),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2600, 1600, 5160],
        rows: [
          new TableRow({ children: [hdrCell("Column", 2600), hdrCell("Type", 1600), hdrCell("Description", 5160)] }),
          ...[
            ["customer_id", "String", "Unique customer identifier (CUST-0001 to CUST-0500)"],
            ["signup_date", "Date", "Date the customer first subscribed to the platform"],
            ["churn_date", "Date / Null", "Date of cancellation; null if the customer is still active"],
            ["plan", "Categorical", "Subscription tier: Starter / Growth / Pro / Enterprise"],
            ["region", "Categorical", "Geography: North America / Europe / Asia-Pacific / Latin America"],
            ["acquisition_source", "Categorical", "Organic / Paid Search / Referral / Social Media / Direct"],
            ["churned", "Binary (0/1)", "1 = churned, 0 = currently active"],
            ["churn_reason", "String / Null", "Primary stated reason for cancellation"],
            ["monthly_fee", "Integer ($)", "Monthly recurring revenue contribution per customer"],
            ["lifetime_value", "Float ($)", "Total revenue earned over the customer's active tenure"],
            ["lifetime_months", "Float", "Duration of subscription measured in months"],
            ["support_tickets", "Integer", "Total number of support tickets opened"],
            ["avg_logins_per_month", "Float", "Average product logins per calendar month (engagement proxy)"],
            ["nps_score", "Integer (1\u201310)", "Net Promoter Score at last survey"],
          ].map((r, i) => new TableRow({
            children: [
              cell(r[0], { width: 2600, fill: i % 2 === 0 ? LIGHT_GRAY : WHITE, bold: true }),
              cell(r[1], { width: 1600, fill: i % 2 === 0 ? LIGHT_GRAY : WHITE, center: true }),
              cell(r[2], { width: 5160, fill: i % 2 === 0 ? LIGHT_GRAY : WHITE }),
            ],
          })),
        ],
      }),

      spacer(160),
      heading2("2.2 Plan Distribution & Churn Assumptions"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2340, 1560, 1560, 1980, 1920],
        rows: [
          new TableRow({ children: [hdrCell("Plan",2340), hdrCell("Customer Share",1560), hdrCell("Monthly Fee",1560), hdrCell("Churn Probability",1980), hdrCell("Avg LTV ($)",1920)] }),
          ...["Starter|37%|$29|38%|$324","Growth|30%|$79|22%|$806","Pro|25%|$199|14%|$2,287","Enterprise|10%|$499|7%|$6,306"].map((r, i) => {
            const [plan, share, fee, prob, ltv] = r.split("|");
            const fills = [LIGHT_RED, LIGHT_AMBER, LIGHT_BLUE, LIGHT_GREEN];
            return new TableRow({ children: [
              cell(plan, { width: 2340, fill: fills[i], bold: true }),
              cell(share, { width: 1560, fill: fills[i], center: true }),
              cell(fee, { width: 1560, fill: fills[i], center: true }),
              cell(prob, { width: 1980, fill: fills[i], center: true, bold: true }),
              cell(ltv, { width: 1920, fill: fills[i], center: true }),
            ]});
          }),
        ],
      }),

      // Page break
      new Paragraph({ children: [new PageBreak()], spacing: { before: 0, after: 0 } }),

      // ── SECTION 3: CHURN ANALYSIS ─────────────────────────────────────────
      heading1("3. Churn Analysis"),

      heading2("3.1 Overall Churn Metrics"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [3120, 3120, 3120],
        rows: [
          new TableRow({ children: [hdrCell("Metric",3120), hdrCell("Value",3120), hdrCell("Benchmark*",3120)] }),
          ...[ ["Total Customers","500","—"], ["Active Customers","386","—"], ["Churned Customers","114","—"],
               ["Overall Churn Rate","22.8%","5–10% (healthy SaaS)"], ["Active MRR","$57,364","—"],
               ["MRR Lost to Churn","$7,746","—"], ["Avg Customer LTV","$1,519","—"],
               ["Avg Lifetime — Active","~12.5 months","—"], ["Avg Lifetime — Churned","~11 months","—"],
          ].map((r, i) => new TableRow({ children: [
            cell(r[0], { width: 3120, fill: i%2===0 ? LIGHT_GRAY : WHITE, bold: true }),
            cell(r[1], { width: 3120, fill: i%2===0 ? LIGHT_GRAY : WHITE, center: true }),
            cell(r[2], { width: 3120, fill: i%2===0 ? LIGHT_GRAY : WHITE, center: true, textColor: "6B7280" }),
          ]})),
        ],
      }),
      spacer(80),
      para([run("*Industry benchmarks for SaaS businesses with monthly billing. Annual churn rates above 15% are generally considered at-risk.", { size: 18, italics: true, color: "6B7280" })], { after: 160 }),

      heading2("3.2 Churn by Subscription Plan"),
      para([run("Plan tier is the single strongest predictor of churn. Starter customers churn at a rate nearly 9\u00D7 higher than Enterprise customers, yet Starter represents the largest customer segment at 37% of the base.", { size: 22 })], { after: 120 }),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1800, 1400, 1400, 1560, 1600, 1600],
        rows: [
          new TableRow({ children: [hdrCell("Plan",1800), hdrCell("Customers",1400), hdrCell("Churned",1400), hdrCell("Churn Rate",1560), hdrCell("Active MRR ($)",1600), hdrCell("Avg LTV ($)",1600)] }),
          ...[ ["Starter","185","66","35.7%","$3,451","$324",LIGHT_RED,RED],
               ["Growth","147","36","24.5%","$8,769","$806",LIGHT_AMBER,ORANGE],
               ["Pro","119","10","8.4%","$21,691","$2,287",LIGHT_BLUE,MED_BLUE],
               ["Enterprise","49","2","4.1%","$23,453","$6,306",LIGHT_GREEN,GREEN],
          ].map(r => new TableRow({ children: [
            cell(r[0], { width: 1800, fill: r[6], bold: true, textColor: r[7] }),
            cell(r[1], { width: 1400, fill: r[6], center: true }),
            cell(r[2], { width: 1400, fill: r[6], center: true }),
            cell(r[3], { width: 1560, fill: r[6], center: true, bold: true, textColor: r[7] }),
            cell(r[4], { width: 1600, fill: r[6], center: true }),
            cell(r[5], { width: 1600, fill: r[6], center: true }),
          ]})),
        ],
      }),

      spacer(160),
      heading2("3.3 Churn Reasons"),
      para([run("Analysis of 114 churned customers reveals that the top three reasons are all commercially addressable — none are structural or uncontrollable.", { size: 22 })], { after: 120 }),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [540, 4320, 2160, 2340],
        rows: [
          new TableRow({ children: [hdrCell("#",540), hdrCell("Churn Reason",4320), hdrCell("Customers",2160), hdrCell("% of Churners",2340)] }),
          ...[
            ["1","Switched to Competitor","25","21.9%", LIGHT_RED],
            ["2","Lack of Features","23","20.2%", LIGHT_RED],
            ["3","Price Too High","23","20.2%", LIGHT_AMBER],
            ["4","No Longer Needed","18","15.8%", LIGHT_AMBER],
            ["5","Poor Support","16","14.0%", LIGHT_GRAY],
            ["6","Budget Cuts","9","7.9%", LIGHT_GRAY],
          ].map(r => new TableRow({ children: [
            cell(r[0], { width: 540, fill: r[4], center: true, bold: true }),
            cell(r[1], { width: 4320, fill: r[4] }),
            cell(r[2], { width: 2160, fill: r[4], center: true }),
            cell(r[3], { width: 2340, fill: r[4], center: true, bold: true }),
          ]})),
        ],
      }),

      spacer(160),
      heading2("3.4 Regional Churn Analysis"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2800, 1640, 1640, 1640, 1640],
        rows: [
          new TableRow({ children: [hdrCell("Region",2800), hdrCell("Customers",1640), hdrCell("Churned",1640), hdrCell("Churn Rate",1640), hdrCell("Avg LTV ($)",1640)] }),
          ...[ ["North America","192","43","22.4%","$1,492",WHITE],
               ["Europe","155","36","23.2%","$1,551",LIGHT_GRAY],
               ["Asia-Pacific","104","22","21.2%","$1,558",WHITE],
               ["Latin America","49","13","26.5%","$1,445",LIGHT_GRAY],
          ].map(r => new TableRow({ children: [
            cell(r[0], { width: 2800, fill: r[5], bold: true }),
            cell(r[1], { width: 1640, fill: r[5], center: true }),
            cell(r[2], { width: 1640, fill: r[5], center: true }),
            cell(r[3], { width: 1640, fill: r[5], center: true }),
            cell(r[4], { width: 1640, fill: r[5], center: true }),
          ]})),
        ],
      }),

      // Page break
      new Paragraph({ children: [new PageBreak()], spacing: { before: 0, after: 0 } }),

      // ── SECTION 4: COHORT & ENGAGEMENT ────────────────────────────────────
      heading1("4. Cohort & Engagement Analysis"),

      heading2("4.1 Monthly Cohort Retention"),
      para([run("Retention rates vary meaningfully by signup month. Early 2023 cohorts show stronger retention (80%+), while mid-2023 cohorts dip below 70%, suggesting a product or onboarding change may have negatively impacted that period.", { size: 22 })], { after: 120 }),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2200, 1640, 1640, 1960, 1920],
        rows: [
          new TableRow({ children: [hdrCell("Signup Month",2200), hdrCell("Cohort Size",1640), hdrCell("Still Active",1640), hdrCell("Retention Rate",1960), hdrCell("Status",1920)] }),
          ...[
            ["2023-01","21","18","85.7%","High Retention",LIGHT_GREEN,GREEN],
            ["2023-02","11","9","81.8%","High Retention",LIGHT_GREEN,GREEN],
            ["2023-03","31","24","77.4%","Monitor",LIGHT_AMBER,ORANGE],
            ["2023-04","26","21","80.8%","High Retention",LIGHT_GREEN,GREEN],
            ["2023-05","19","15","78.9%","Monitor",LIGHT_AMBER,ORANGE],
            ["2023-06","25","15","60.0%","At Risk",LIGHT_RED,RED],
          ].map(r => new TableRow({ children: [
            cell(r[0], { width: 2200, fill: r[5], bold: true }),
            cell(r[1], { width: 1640, fill: r[5], center: true }),
            cell(r[2], { width: 1640, fill: r[5], center: true }),
            cell(r[3], { width: 1960, fill: r[5], center: true, bold: true, textColor: r[6] }),
            cell(r[4], { width: 1920, fill: r[5], center: true, textColor: r[6] }),
          ]})),
          new TableRow({ children: [
            cell("... (24 cohorts total)", { width: 9360, fill: LIGHT_GRAY, center: true, textColor: "6B7280" }),
          ]}),
        ],
      }),

      spacer(160),
      heading2("4.2 Engagement: Active vs. Churned Customers"),
      para([run("Product engagement data reveals a significant behavioral gap between customers who stay and those who leave. Login frequency is the strongest leading indicator of churn risk.", { size: 22 })], { after: 120 }),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [3120, 2080, 2080, 2080],
        rows: [
          new TableRow({ children: [hdrCell("Metric",3120), hdrCell("Active Customers",2080), hdrCell("Churned Customers",2080), hdrCell("Gap",2080)] }),
          ...[ ["Avg NPS Score","5.5","5.6","\u22120.1",LIGHT_GRAY, "6B7280"],
               ["Avg Logins / Month","18.9","8.2","\u221210.7 \u26A0\uFE0F",LIGHT_RED, RED],
               ["Avg Support Tickets","1.97","2.09","+0.12",LIGHT_AMBER, ORANGE],
          ].map(r => new TableRow({ children: [
            cell(r[0], { width: 3120, fill: r[4], bold: true }),
            cell(r[1], { width: 2080, fill: LIGHT_GREEN, center: true, bold: true, textColor: GREEN }),
            cell(r[2], { width: 2080, fill: LIGHT_RED, center: true, bold: true, textColor: RED }),
            cell(r[3], { width: 2080, fill: r[4], center: true, bold: true, textColor: r[5] }),
          ]})),
        ],
      }),
      spacer(100),
      para([
        run("\uD83D\uDCA1 Key Insight: ", { bold: true, color: DARK_BLUE, size: 22 }),
        run("Customers who churn log in 57% less frequently than active customers. Setting an automated alert at <10 logins/month during months 1\u20133 would create an actionable early-warning system to trigger CSM outreach before the customer decides to leave.", { size: 22 }),
      ], { after: 160 }),

      heading2("4.3 Monthly Churn Volume Trend"),
      para([run("Churn volume showed an accelerating trend in Q4 2024, with December 2024 recording the highest single-month churn (26 customers, $1,834 MRR lost). This spike warrants investigation into whether a pricing change, competitor launch, or product issue coincided with that period.", { size: 22 })], { after: 120 }),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [3120, 3120, 3120],
        rows: [
          new TableRow({ children: [hdrCell("Month",3120), hdrCell("Customers Churned",3120), hdrCell("MRR Lost ($)",3120)] }),
          ...[ ["2024-07","7","$303",WHITE], ["2024-08","9","$361",LIGHT_GRAY],
               ["2024-09","7","$573",WHITE], ["2024-10","10","$960",LIGHT_GRAY],
               ["2024-11","13","$847",LIGHT_AMBER], ["2024-12","26 \uD83D\uDD34","$1,834",LIGHT_RED],
          ].map(r => new TableRow({ children: [
            cell(r[0], { width: 3120, fill: r[3], bold: true }),
            cell(r[1], { width: 3120, fill: r[3], center: true }),
            cell(r[2], { width: 3120, fill: r[3], center: true }),
          ]})),
        ],
      }),

      // Page break
      new Paragraph({ children: [new PageBreak()], spacing: { before: 0, after: 0 } }),

      // ── SECTION 5: RECOMMENDATIONS ───────────────────────────────────────
      heading1("5. Strategic Recommendations"),
      para([run("Based on the analysis of 500 customer records, six priority recommendations are presented below, ranked by expected impact and urgency. Together they target reducing overall churn from 22.8% to below 15% within 12 months.", { size: 22 })], { after: 200 }),

      // Rec 1
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [9360],
        rows: [new TableRow({ children: [new TableCell({
          width: { size: 9360, type: WidthType.DXA },
          borders: { ...noBorders(), left: { style: BorderStyle.SINGLE, size: 24, color: RED } },
          shading: { fill: LIGHT_RED, type: ShadingType.CLEAR },
          margins: { top: 160, bottom: 160, left: 240, right: 240 },
          children: [
            new Paragraph({ spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "\uD83D\uDD34  REC 1 \u2014 CRITICAL  |  Address Price Sensitivity", font: "Arial", size: 24, bold: true, color: RED })] }),
            new Paragraph({ spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "Price is a top-3 churn driver (20.2% of churners). Introduce annual billing with a 15\u201320% discount, a lightweight Lite tier at ~$15/month, and startup discount programmes to reduce downgrade-to-cancel behaviour.", font: "Arial", size: 21, color: "1A1A2E" })] }),
            new Paragraph({ spacing: { before: 0, after: 0 }, children: [
              new TextRun({ text: "Action: ", font: "Arial", size: 21, bold: true }),
              new TextRun({ text: "Launch annual pricing with 20% discount; add Lite tier; create a startup offer requiring proof of funding stage.", font: "Arial", size: 21 }),
            ] }),
            new Paragraph({ spacing: { before: 60, after: 0 }, children: [
              new TextRun({ text: "Target: ", font: "Arial", size: 21, bold: true }),
              new TextRun({ text: "Reduce price-driven churn from 20.2% to <12% of churners within 2 quarters.", font: "Arial", size: 21 }),
            ] }),
            new Paragraph({ spacing: { before: 60, after: 0 }, children: [
              new TextRun({ text: "Timeline: ", font: "Arial", size: 21, bold: true }),
              new TextRun({ text: "Q3 2025", font: "Arial", size: 21 }),
            ] }),
          ],
        })]})],
      }),
      spacer(120),

      // Rec 2
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [9360],
        rows: [new TableRow({ children: [new TableCell({
          width: { size: 9360, type: WidthType.DXA },
          borders: { ...noBorders(), left: { style: BorderStyle.SINGLE, size: 24, color: RED } },
          shading: { fill: LIGHT_RED, type: ShadingType.CLEAR },
          margins: { top: 160, bottom: 160, left: 240, right: 240 },
          children: [
            new Paragraph({ spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "\uD83D\uDD34  REC 2 \u2014 CRITICAL  |  Close Feature Gaps", font: "Arial", size: 24, bold: true, color: RED })] }),
            new Paragraph({ spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "Lack of features drives 20.2% of churns. Accelerate the product roadmap by running quarterly surveys tied to churn cohorts, and gate key features at Growth+ to incentivise plan upgrades.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Action: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "Quarterly feature surveys; prioritise top 3 requests per plan tier; monthly product changelog to all customers.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 60, after: 0 }, children: [new TextRun({ text: "Target: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "Reduce feature-churn by 25% within 2 quarters.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 60, after: 0 }, children: [new TextRun({ text: "Timeline: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "Q3 2025", font: "Arial", size: 21 })] }),
          ],
        })]})],
      }),
      spacer(120),

      // Rec 3
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [9360],
        rows: [new TableRow({ children: [new TableCell({
          width: { size: 9360, type: WidthType.DXA },
          borders: { ...noBorders(), left: { style: BorderStyle.SINGLE, size: 24, color: ORANGE } },
          shading: { fill: LIGHT_AMBER, type: ShadingType.CLEAR },
          margins: { top: 160, bottom: 160, left: 240, right: 240 },
          children: [
            new Paragraph({ spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "\uD83D\uDFE0  REC 3 \u2014 HIGH  |  Build an Engagement Early-Warning System", font: "Arial", size: 24, bold: true, color: ORANGE })] }),
            new Paragraph({ spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "Churned customers average 8.2 logins/month vs. 18.9 for active customers. An automated trigger at <10 logins/month in months 1\u20133 can surface at-risk accounts before they decide to cancel.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Action: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "Build login-frequency alerting; trigger in-app onboarding tour + personalised CSM email at day 45 for low-engagement accounts.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 60, after: 0 }, children: [new TextRun({ text: "Target: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "Reduce early-stage churn (months 1\u20133) by 20%.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 60, after: 0 }, children: [new TextRun({ text: "Timeline: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "Q3 2025", font: "Arial", size: 21 })] }),
          ],
        })]})],
      }),
      spacer(120),

      // Rec 4
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [9360],
        rows: [new TableRow({ children: [new TableCell({
          width: { size: 9360, type: WidthType.DXA },
          borders: { ...noBorders(), left: { style: BorderStyle.SINGLE, size: 24, color: ORANGE } },
          shading: { fill: LIGHT_AMBER, type: ShadingType.CLEAR },
          margins: { top: 160, bottom: 160, left: 240, right: 240 },
          children: [
            new Paragraph({ spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "\uD83D\uDFE0  REC 4 \u2014 HIGH  |  Overhaul Starter Plan Onboarding", font: "Arial", size: 24, bold: true, color: ORANGE })] }),
            new Paragraph({ spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "Starter plan customers churn at 35.7% \u2014 the largest segment and biggest churn contributor. A structured 30-day onboarding journey with a free setup call and interactive product tours can meaningfully reduce early drop-off.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Action: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "5-email 30-day onboarding sequence; free 30-min setup call for all new Starter customers; in-app feature checklist.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 60, after: 0 }, children: [new TextRun({ text: "Target: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "Bring Starter churn from 35.7% to <25% within 3 quarters.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 60, after: 0 }, children: [new TextRun({ text: "Timeline: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "Q4 2025", font: "Arial", size: 21 })] }),
          ],
        })]})],
      }),
      spacer(120),

      // Rec 5
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [9360],
        rows: [new TableRow({ children: [new TableCell({
          width: { size: 9360, type: WidthType.DXA },
          borders: { ...noBorders(), left: { style: BorderStyle.SINGLE, size: 24, color: MED_BLUE } },
          shading: { fill: LIGHT_BLUE, type: ShadingType.CLEAR },
          margins: { top: 160, bottom: 160, left: 240, right: 240 },
          children: [
            new Paragraph({ spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "\uD83D\uDFE1  REC 5 \u2014 MEDIUM  |  Counter Competitive Displacement", font: "Arial", size: 24, bold: true, color: MED_BLUE })] }),
            new Paragraph({ spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "Switching to a competitor is the single top churn reason (21.9%). Competitive win-back campaigns and at-risk retention discounts can recover a meaningful share of these customers.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Action: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "Build competitive battle cards; offer 10% retention discount for 3 months to at-risk long-tenure accounts; deploy 30\u201360 day post-churn win-back email sequence.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 60, after: 0 }, children: [new TextRun({ text: "Target: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "Recover 10\u201315% of competitively lost customers.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 60, after: 0 }, children: [new TextRun({ text: "Timeline: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "Q4 2025", font: "Arial", size: 21 })] }),
          ],
        })]})],
      }),
      spacer(120),

      // Rec 6
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [9360],
        rows: [new TableRow({ children: [new TableCell({
          width: { size: 9360, type: WidthType.DXA },
          borders: { ...noBorders(), left: { style: BorderStyle.SINGLE, size: 24, color: GREEN } },
          shading: { fill: LIGHT_GREEN, type: ShadingType.CLEAR },
          margins: { top: 160, bottom: 160, left: 240, right: 240 },
          children: [
            new Paragraph({ spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "\uD83D\uDFE2  REC 6 \u2014 MAINTAIN  |  Double Down on Enterprise", font: "Arial", size: 24, bold: true, color: GREEN })] }),
            new Paragraph({ spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "Enterprise churns at just 4.1% and generates an average LTV of $6,306 \u2014 nearly 20\u00D7 that of a Starter customer. Expanding this segment is the highest-ROI growth lever available.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: "Action: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "Assign dedicated Customer Success Managers to all Enterprise accounts; launch Quarterly Business Reviews (QBRs); invest in Account-Based Marketing to expand the Enterprise pipeline.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 60, after: 0 }, children: [new TextRun({ text: "Target: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "Grow Enterprise base by 25% YoY while maintaining <5% churn.", font: "Arial", size: 21 })] }),
            new Paragraph({ spacing: { before: 60, after: 0 }, children: [new TextRun({ text: "Timeline: ", font: "Arial", size: 21, bold: true }), new TextRun({ text: "Ongoing from Q3 2025", font: "Arial", size: 21 })] }),
          ],
        })]})],
      }),

      // Page break
      new Paragraph({ children: [new PageBreak()], spacing: { before: 0, after: 0 } }),

      // ── SECTION 6: FILES & HOW TO REPRODUCE ──────────────────────────────
      heading1("6. Project Files & Reproduction Guide"),

      heading2("6.1 Deliverable Files"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [3600, 5760],
        rows: [
          new TableRow({ children: [hdrCell("File",3600), hdrCell("Description",5760)] }),
          ...[
            ["Customer_Churn_Analysis.xlsx", "6-sheet Excel workbook: Dashboard, Customer Data, Cohort Analysis, Plan & Region Analysis, Monthly Trends, Recommendations", WHITE],
            ["README.md", "Full project report and documentation (Markdown format)", LIGHT_GRAY],
            ["Churn_Analysis_Report.docx", "This Word document — executive-grade project report", WHITE],
            ["build_churn_analysis.py", "Python script: synthetic data generation and metric computation", LIGHT_GRAY],
            ["build_excel.py", "Python script: Excel workbook construction with openpyxl", WHITE],
            ["raw_data.csv", "500-row synthetic customer dataset (all attributes)", LIGHT_GRAY],
          ].map(r => new TableRow({ children: [
            cell(r[0], { width: 3600, fill: r[2], bold: true, textColor: MED_BLUE }),
            cell(r[1], { width: 5760, fill: r[2] }),
          ]})),
        ],
      }),

      spacer(160),
      heading2("6.2 How to Reproduce the Analysis"),
      para([run("Requirements: Python 3.x with pandas, numpy, openpyxl; Node.js with docx package.", { size: 22, bold: true })], { after: 80 }),
      para([run("Step 1 \u2014 Install dependencies:", { size: 22, bold: true })], { after: 40 }),
      para([run("pip install pandas numpy openpyxl", { size: 20, color: MED_BLUE })], { before: 0, after: 80, indent: 720 }),
      para([run("npm install -g docx", { size: 20, color: MED_BLUE })], { before: 0, after: 120, indent: 720 }),
      para([run("Step 2 \u2014 Generate data and compute metrics:", { size: 22, bold: true })], { after: 40 }),
      para([run("python build_churn_analysis.py", { size: 20, color: MED_BLUE })], { before: 0, after: 120, indent: 720 }),
      para([run("Step 3 \u2014 Build the Excel workbook:", { size: 22, bold: true })], { after: 40 }),
      para([run("python build_excel.py", { size: 20, color: MED_BLUE })], { before: 0, after: 120, indent: 720 }),
      para([run("Step 4 \u2014 Build this Word report:", { size: 22, bold: true })], { after: 40 }),
      para([run("node build_word.js", { size: 20, color: MED_BLUE })], { before: 0, after: 160, indent: 720 }),
      para([run("To change the dataset size, edit N = 500 on line 1 of build_churn_analysis.py and re-run all steps.", { size: 22, italics: true, color: "6B7280" })]),

      spacer(160),
      heading2("6.3 Tools & Technologies"),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2340, 7020],
        rows: [
          new TableRow({ children: [hdrCell("Tool / Library",2340), hdrCell("Purpose",7020)] }),
          ...[
            ["Python 3.x","Core language for data generation, metric computation, and file building",WHITE],
            ["pandas","Data manipulation, groupby aggregations, cohort construction",LIGHT_GRAY],
            ["numpy","Statistical distributions and random number generation (seed=42)",WHITE],
            ["openpyxl","Excel workbook creation with formatting, formulas, and charts",LIGHT_GRAY],
            ["docx (npm)","Word document generation with professional styles and tables",WHITE],
            ["Microsoft Excel","Dashboard consumption, chart rendering, and sharing",LIGHT_GRAY],
          ].map(r => new TableRow({ children: [
            cell(r[0], { width: 2340, fill: r[2], bold: true }),
            cell(r[1], { width: 7020, fill: r[2] }),
          ]})),
        ],
      }),

      spacer(200),

      // ── APPENDIX ──────────────────────────────────────────────────────────
      heading1("Appendix: Assumptions & Limitations"),
      bullet("All data is synthetic — generated to be statistically realistic but not derived from any real company or customers."),
      bullet("Churn probabilities are fixed per plan tier and do not vary with time (no seasonality or cohort aging is modelled)."),
      bullet("MRR is constant per customer — expansion revenue, upsells, and discounts are not modelled."),
      bullet("NPS scores are independently sampled; in real data they would correlate more strongly with login behaviour."),
      bullet("Regional pricing differences are not modelled — the same fee applies across all geographies."),
      bullet("Support ticket volume is independently sampled and does not influence churn probability in this simulation."),
      spacer(80),
      para([run("This report was generated programmatically using Python and Node.js. All figures are derived from the synthetic dataset described in Section 2. Recommendations are directional and should be validated against real product usage data and customer interviews before implementation.", { size: 20, italics: true, color: "6B7280" })]),
    ],
  }],
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync('/home/claude/Churn_Analysis_Report.docx', buffer);
  console.log('Word document saved.');
});
