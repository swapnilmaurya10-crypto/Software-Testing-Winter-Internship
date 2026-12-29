const fs = require("fs");
const path = require("path");
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  AlignmentType,
  BorderStyle,
  ShadingType,
  ExternalHyperlink,
  Header,
  Footer,
  PageNumber,
  PageBreak,
  VerticalAlign,
  TableLayoutType,
} = require("docx");

// ── Design Palette & Typography ──────────────────────────────────────────────
const FONT = "Calibri";
const COLOR = {
  navy: "1B365D",
  navyDark: "122643",
  teal: "0E7490",
  tealLight: "ECFEFF",
  tealBorder: "67E8F9",
  slateBg: "F1F5F9",
  rowAlt: "F8FAFC",
  border: "CBD5E1",
  borderLight: "E2E8F0",
  text: "1E293B",
  muted: "64748B",
  white: "FFFFFF",
  link: "0369A1",
  amberBg: "FEF3C7",
  amberText: "92400E",
  greenBg: "DCFCE7",
  greenText: "166534",
  blueBg: "DBEAFE",
  blueText: "1E40AF",
  purpleBg: "EDE9FE",
  purpleText: "5B21B6",
};

// Page geometry (US Letter: 8.5 x 11 in = 12240 x 15840 twips)
const MARGIN_LR = 936; // 0.65 in
const MARGIN_TB = 820; // ~0.57 in
const CONTENT_WIDTH = 12240 - MARGIN_LR * 2; // 10368 twips (7.2 in)

// ── Helper Builders ──────────────────────────────────────────────────────────
const noBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const thinBorder = (color = COLOR.border, size = 4) => ({
  style: BorderStyle.SINGLE,
  size,
  color,
});
const allBorders = (color = COLOR.border, size = 4) => ({
  top: thinBorder(color, size),
  bottom: thinBorder(color, size),
  left: thinBorder(color, size),
  right: thinBorder(color, size),
});
const noBorders = {
  top: noBorder,
  bottom: noBorder,
  left: noBorder,
  right: noBorder,
};

function run(text, opts = {}) {
  return new TextRun({
    text,
    font: FONT,
    size: opts.size ?? 20, // half-points (20 = 10pt)
    bold: opts.bold ?? false,
    italics: opts.italics ?? false,
    color: opts.color ?? COLOR.text,
  });
}

function link(text, url, size = 18) {
  return new ExternalHyperlink({
    link: url,
    children: [
      new TextRun({
        text,
        font: FONT,
        size,
        color: COLOR.link,
        underline: {},
      }),
    ],
  });
}

function sectionHeading(number, title, spaceBefore = 220) {
  return new Paragraph({
    spacing: { before: spaceBefore, after: 100 },
    border: {
      bottom: { style: BorderStyle.SINGLE, size: 12, color: COLOR.teal, space: 4 },
    },
    children: [
      new TextRun({
        text: `${number}  `,
        font: FONT,
        size: 24,
        bold: true,
        color: COLOR.teal,
      }),
      new TextRun({
        text: title,
        font: FONT,
        size: 24,
        bold: true,
        color: COLOR.navy,
      }),
    ],
  });
}

function bodyPara(children, opts = {}) {
  return new Paragraph({
    alignment: opts.align ?? AlignmentType.JUSTIFIED,
    spacing: {
      before: opts.before ?? 0,
      after: opts.after ?? 95,
      line: opts.line ?? 272, // ~1.13x spacing
    },
    children: Array.isArray(children) ? children : [run(children, opts)],
  });
}

function cell(children, opts = {}) {
  return new TableCell({
    width: opts.width ? { size: opts.width, type: WidthType.DXA } : undefined,
    columnSpan: opts.columnSpan,
    verticalAlign: opts.vAlign ?? VerticalAlign.CENTER,
    shading: opts.fill
      ? { type: ShadingType.CLEAR, color: "auto", fill: opts.fill }
      : undefined,
    borders: opts.borders ?? allBorders(COLOR.border, 4),
    margins: opts.margins ?? { top: 85, bottom: 85, left: 120, right: 120 },
    children: Array.isArray(children) ? children : [children],
  });
}

function badgeCell(label, bgHex, textHex, width) {
  return cell(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 0 },
      children: [
        new TextRun({
          text: label,
          font: FONT,
          size: 16,
          bold: true,
          color: textHex,
        }),
      ],
    }),
    {
      width,
      fill: bgHex,
      margins: { top: 70, bottom: 70, left: 80, right: 80 },
    }
  );
}

// ── Prose for Requirement 1 (~150 words) ─────────────────────────────────────
const manualVsAutoPara =
  "Manual testing relies on human testers executing test cases step by step without scripts, making it ideal for exploratory, ad-hoc, and usability checks where human judgment matters—for instance, reviewing whether a login screen looks aligned and displays clear error messages. Automation testing uses specialized tools and code to run predefined checks repeatedly, delivering faster and more consistent results; for example, running a Selenium or Playwright script across multiple builds to verify login and checkout flows automatically.";

const funcVsNonFuncPara =
  "Functional testing verifies what an application does against its business requirements, producing clear pass or fail outcomes. An example is checking that applying a valid coupon code accurately reduces a shopping cart total. Non-functional testing evaluates how well the system performs under operational conditions, focusing on attributes such as speed, scalability, security, and reliability. For example, load testing ensures an e-commerce checkout page still responds within two seconds when thousands of concurrent users visit during a flash sale.";

const countWords = (s) => s.trim().split(/\s+/).length;
const req1WordCount = countWords(manualVsAutoPara) + countWords(funcVsNonFuncPara);
console.log(
  `Section 3 prose word count: Manual/Auto=${countWords(manualVsAutoPara)}, Func/NonFunc=${countWords(funcVsNonFuncPara)}, Total=${req1WordCount} words`
);

// ── Build Document Content ───────────────────────────────────────────────────
const headerBar = new Table({
  width: { size: CONTENT_WIDTH, type: WidthType.DXA },
  layout: TableLayoutType.FIXED,
  columnWidths: [CONTENT_WIDTH],
  rows: [
    new TableRow({
      children: [
        cell(
          [
            new Paragraph({
              spacing: { before: 20, after: 55 },
              children: [
                new TextRun({
                  text: "YUVAINTERN  •  SOFTWARE TESTING WINTER INTERNSHIP",
                  font: FONT,
                  size: 16,
                  bold: true,
                  color: "BAE6FD",
                }),
              ],
            }),
            new Paragraph({
              spacing: { before: 0, after: 40 },
              children: [
                new TextRun({
                  text: "Week 1: Testing Basics",
                  font: FONT,
                  size: 40,
                  bold: true,
                  color: COLOR.white,
                }),
              ],
            }),
            new Paragraph({
              spacing: { before: 0, after: 20 },
              children: [
                new TextRun({
                  text: "Foundational Study of Software Testing Approaches, Levels, and Application Analysis",
                  font: FONT,
                  size: 20,
                  italics: true,
                  color: "E2E8F0",
                }),
              ],
            }),
          ],
          {
            width: CONTENT_WIDTH,
            fill: COLOR.navy,
            borders: {
              top: noBorder,
              left: noBorder,
              right: noBorder,
              bottom: { style: BorderStyle.SINGLE, size: 24, color: COLOR.teal },
            },
            margins: { top: 200, bottom: 185, left: 260, right: 260 },
          }
        ),
      ],
    }),
  ],
});

const REPO_URL = "https://github.com/swapnilmaurya10-crypto/Software-Testing-Winter-Internship";
const WEEK1_URL = `${REPO_URL}/tree/main/Week-1`;

const metaStrip = new Table({
  width: { size: CONTENT_WIDTH, type: WidthType.DXA },
  layout: TableLayoutType.FIXED,
  columnWidths: [5568, 4800],
  rows: [
    new TableRow({
      children: [
        ["Name:", "Swapnil Maurya"],
        ["Date:", "December 29, 2026"],
      ].map(([label, val], idx) =>
        cell(
          new Paragraph({
            spacing: { before: 0, after: 0 },
            children: [
              new TextRun({ text: `${label}  `, font: FONT, size: 17, bold: true, color: COLOR.teal }),
              new TextRun({ text: val, font: FONT, size: 17, bold: true, color: COLOR.navy }),
            ],
          }),
          {
            width: idx === 0 ? 5568 : 4800,
            fill: COLOR.slateBg,
            borders: {
              top: noBorder,
              bottom: thinBorder(COLOR.borderLight, 4),
              left: idx === 0 ? thinBorder(COLOR.border, 4) : thinBorder(COLOR.borderLight, 4),
              right: idx === 1 ? thinBorder(COLOR.border, 4) : noBorder,
            },
            margins: { top: 62, bottom: 62, left: 150, right: 120 },
          }
        )
      ),
    }),
    new TableRow({
      children: [
        ["Task:", "Week 1 — Testing Basics (Task 1 of 4)"],
        ["Category:", "Software Testing / Quality Assurance"],
      ].map(([label, val], idx) =>
        cell(
          new Paragraph({
            spacing: { before: 0, after: 0 },
            children: [
              new TextRun({ text: `${label}  `, font: FONT, size: 17, bold: true, color: COLOR.teal }),
              new TextRun({ text: val, font: FONT, size: 17, bold: true, color: COLOR.navy }),
            ],
          }),
          {
            width: idx === 0 ? 5568 : 4800,
            fill: COLOR.slateBg,
            borders: {
              top: noBorder,
              bottom: thinBorder(COLOR.borderLight, 4),
              left: idx === 0 ? thinBorder(COLOR.border, 4) : thinBorder(COLOR.borderLight, 4),
              right: idx === 1 ? thinBorder(COLOR.border, 4) : noBorder,
            },
            margins: { top: 62, bottom: 62, left: 150, right: 120 },
          }
        )
      ),
    }),
    new TableRow({
      children: [
        cell(
          new Paragraph({
            spacing: { before: 0, after: 0 },
            children: [
              new TextRun({ text: "GitHub Repository:  ", font: FONT, size: 16, bold: true, color: COLOR.teal }),
              link(REPO_URL, REPO_URL, 16),
              new TextRun({ text: "   (Folder: ", font: FONT, size: 15, color: COLOR.muted }),
              link("Week-1", WEEK1_URL, 15),
              new TextRun({ text: ")", font: FONT, size: 15, color: COLOR.muted }),
            ],
          }),
          {
            columnSpan: 2,
            width: CONTENT_WIDTH,
            fill: COLOR.tealLight,
            borders: {
              top: noBorder,
              bottom: thinBorder(COLOR.border, 6),
              left: thinBorder(COLOR.border, 4),
              right: thinBorder(COLOR.border, 4),
            },
            margins: { top: 55, bottom: 55, left: 150, right: 120 },
          }
        ),
      ],
    }),
  ],
});

const articlesTable = new Table({
  width: { size: CONTENT_WIDTH, type: WidthType.DXA },
  layout: TableLayoutType.FIXED,
  columnWidths: [650, 2450, 4468, 2800],
  rows: [
    new TableRow({
      tableHeader: true,
      children: [
        ["#", 650],
        ["Article & Source", 2450],
        ["Direct URL", 4468],
        ["Key Concept Covered", 2800],
      ].map(([h, w], i) =>
        cell(
          new Paragraph({
            alignment: i === 0 ? AlignmentType.CENTER : AlignmentType.LEFT,
            spacing: { before: 0, after: 0 },
            children: [run(h, { size: 17, bold: true, color: COLOR.white })],
          }),
          {
            width: w,
            fill: COLOR.navy,
            margins: { top: 75, bottom: 75, left: 100, right: 100 },
          }
        )
      ),
    }),
    new TableRow({
      children: [
        cell(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [run("1", { size: 18, bold: true, color: COLOR.teal })],
          }),
          { width: 650, fill: COLOR.white }
        ),
        cell(
          [
            new Paragraph({
              spacing: { before: 0, after: 20 },
              children: [run("Manual Testing vs Automated Testing", { size: 17, bold: true, color: COLOR.navy })],
            }),
            new Paragraph({
              spacing: { before: 0, after: 0 },
              children: [run("GeeksforGeeks", { size: 16, italics: true, color: COLOR.muted })],
            }),
          ],
          { width: 2450, fill: COLOR.white }
        ),
        cell(
          new Paragraph({
            spacing: { before: 0, after: 0, line: 225 },
            children: [
              link(
                "https://www.geeksforgeeks.org/software-testing/software-engineering-differences-between-manual-and-automation-testing/",
                "https://www.geeksforgeeks.org/software-testing/software-engineering-differences-between-manual-and-automation-testing/",
                15
              ),
            ],
          }),
          { width: 4468, fill: COLOR.white }
        ),
        cell(
          new Paragraph({
            spacing: { before: 0, after: 0, line: 230 },
            children: [
              run(
                "Differences in execution, cost, accuracy, flexibility, and ideal use cases for manual vs. scripted testing.",
                { size: 16 }
              ),
            ],
          }),
          { width: 2800, fill: COLOR.white }
        ),
      ],
    }),
    new TableRow({
      children: [
        cell(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [run("2", { size: 18, bold: true, color: COLOR.teal })],
          }),
          { width: 650, fill: COLOR.rowAlt }
        ),
        cell(
          [
            new Paragraph({
              spacing: { before: 0, after: 20 },
              children: [run("The different types of testing in software", { size: 17, bold: true, color: COLOR.navy })],
            }),
            new Paragraph({
              spacing: { before: 0, after: 0 },
              children: [run("Atlassian", { size: 16, italics: true, color: COLOR.muted })],
            }),
          ],
          { width: 2450, fill: COLOR.rowAlt }
        ),
        cell(
          new Paragraph({
            spacing: { before: 0, after: 0, line: 225 },
            children: [
              link(
                "https://www.atlassian.com/continuous-delivery/software-testing/types-of-software-testing",
                "https://www.atlassian.com/continuous-delivery/software-testing/types-of-software-testing",
                15
              ),
            ],
          }),
          { width: 4468, fill: COLOR.rowAlt }
        ),
        cell(
          new Paragraph({
            spacing: { before: 0, after: 0, line: 230 },
            children: [
              run(
                "Unit, integration, functional, end-to-end, acceptance, performance, and smoke testing in continuous delivery.",
                { size: 16 }
              ),
            ],
          }),
          { width: 2800, fill: COLOR.rowAlt }
        ),
      ],
    }),
  ],
});

// Compact visual summary matrix under the ~150-word prose on Page 1
const comparisonMatrix = new Table({
  width: { size: CONTENT_WIDTH, type: WidthType.DXA },
  layout: TableLayoutType.FIXED,
  columnWidths: [1700, 2167, 2167, 2167, 2167],
  rows: [
    new TableRow({
      tableHeader: true,
      children: [
        ["Dimension", 1700],
        ["Manual Testing", 2167],
        ["Automation Testing", 2167],
        ["Functional Testing", 2167],
        ["Non-Functional Testing", 2167],
      ].map(([h, w]) =>
        cell(
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 0, after: 0 },
            children: [run(h, { size: 16, bold: true, color: COLOR.white })],
          }),
          {
            width: w,
            fill: COLOR.teal,
            margins: { top: 65, bottom: 65, left: 70, right: 70 },
          }
        )
      ),
    }),
    ...[
      ["Core Question", "Can a human spot UX flaws?", "Can scripts repeat reliably?", "Does the feature work?", "How well does it perform?"],
      ["Execution", "Human tester (step by step)", "Tools & code (e.g., Selenium)", "Manual or automated", "Mostly tools (e.g., JMeter)"],
      ["Upfront Cost", "Low initial setup cost", "Higher script & tool setup", "Tied to spec coverage", "Requires target metrics"],
      ["Best Suited For", "Exploratory & usability checks", "Regression & CI/CD suites", "Login, cart & form logic", "Load, security & speed"],
    ].map((rowVals, rIdx) =>
      new TableRow({
        children: rowVals.map((val, cIdx) =>
          cell(
            new Paragraph({
              alignment: cIdx === 0 ? AlignmentType.LEFT : AlignmentType.CENTER,
              spacing: { before: 0, after: 0, line: 220 },
              children: [
                run(val, {
                  size: 16,
                  bold: cIdx === 0,
                  color: cIdx === 0 ? COLOR.navy : COLOR.text,
                }),
              ],
            }),
            {
              width: [1700, 2167, 2167, 2167, 2167][cIdx],
              fill: rIdx % 2 === 0 ? COLOR.white : COLOR.rowAlt,
              margins: { top: 60, bottom: 60, left: 85, right: 85 },
            }
          )
        ),
      })
    ),
  ],
});

// Page 2: Six Testing Types (1-2 lines each)
const testingTypesData = [
  {
    name: "Unit Testing",
    category: "Testing Level",
    bg: COLOR.blueBg,
    fg: COLOR.blueText,
    desc: "Validates individual functions or code modules in isolation to catch logic bugs early during development (e.g., via JUnit or Jest).",
  },
  {
    name: "Integration Testing",
    category: "Testing Level",
    bg: COLOR.blueBg,
    fg: COLOR.blueText,
    desc: "Checks that connected modules, APIs, or services exchange data accurately (e.g., checkout updating inventory and database records).",
  },
  {
    name: "System Testing",
    category: "Testing Level",
    bg: COLOR.blueBg,
    fg: COLOR.blueText,
    desc: "Evaluates the fully integrated application end to end against specified requirements in a production-like staging environment.",
  },
  {
    name: "Acceptance Testing",
    category: "Testing Level",
    bg: COLOR.blueBg,
    fg: COLOR.blueText,
    desc: "Confirms the completed software meets business criteria and user needs before release, typically via User Acceptance Testing (UAT).",
  },
  {
    name: "Smoke Testing",
    category: "Build Gate",
    bg: COLOR.amberBg,
    fg: COLOR.amberText,
    desc: "A quick sanity check run on each new build to verify critical flows (like launch and login) work before deeper testing begins.",
  },
  {
    name: "Regression Testing",
    category: "Change Check",
    bg: COLOR.purpleBg,
    fg: COLOR.purpleText,
    desc: "Re-runs existing tests after bug fixes or updates to ensure new changes have not broken previously working functionality.",
  },
];

const testingTypesTable = new Table({
  width: { size: CONTENT_WIDTH, type: WidthType.DXA },
  layout: TableLayoutType.FIXED,
  columnWidths: [1920, 1420, 7028],
  rows: [
    new TableRow({
      tableHeader: true,
      children: [
        ["Testing Type", 1920],
        ["Category", 1420],
        ["Explanation (1–2 Lines)", 7028],
      ].map(([h, w], idx) =>
        cell(
          new Paragraph({
            alignment: idx === 1 ? AlignmentType.CENTER : AlignmentType.LEFT,
            spacing: { before: 0, after: 0 },
            children: [run(h, { size: 18, bold: true, color: COLOR.white })],
          }),
          {
            width: w,
            fill: COLOR.navy,
            margins: { top: 75, bottom: 75, left: 105, right: 105 },
          }
        )
      ),
    }),
    ...testingTypesData.map((item, idx) =>
      new TableRow({
        children: [
          cell(
            new Paragraph({
              spacing: { before: 0, after: 0 },
              children: [run(item.name, { size: 18, bold: true, color: COLOR.navy })],
            }),
            {
              width: 1920,
              fill: idx % 2 === 0 ? COLOR.white : COLOR.rowAlt,
              margins: { top: 82, bottom: 82, left: 105, right: 90 },
            }
          ),
          badgeCell(item.category, item.bg, item.fg, 1420),
          cell(
            new Paragraph({
              alignment: AlignmentType.LEFT,
              spacing: { before: 0, after: 0, line: 245 },
              children: [run(item.desc, { size: 18, color: COLOR.text })],
            }),
            {
              width: 7028,
              fill: idx % 2 === 0 ? COLOR.white : COLOR.rowAlt,
              margins: { top: 82, bottom: 82, left: 115, right: 105 },
            }
          ),
        ],
      })
    ),
  ],
});

// Styled visual progression diagram built cleanly with tables
const progressionDiagram = new Table({
  width: { size: CONTENT_WIDTH, type: WidthType.DXA },
  layout: TableLayoutType.FIXED,
  columnWidths: [2200, 522, 2200, 522, 2200, 524, 2200],
  rows: [
    new TableRow({
      children: [
        ["STEP 1", "Unit Testing", "Isolated Code", COLOR.navy],
        null,
        ["STEP 2", "Integration", "Connected Modules", COLOR.teal],
        null,
        ["STEP 3", "System Testing", "Full Application", COLOR.navy],
        null,
        ["STEP 4", "Acceptance", "Release Sign-Off", COLOR.teal],
      ].map((spec, idx) => {
        if (!spec) {
          return cell(
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 0 },
              children: [run("→", { size: 28, bold: true, color: COLOR.teal })],
            }),
            {
              width: [2200, 522, 2200, 522, 2200, 524, 2200][idx],
              borders: noBorders,
              margins: { top: 40, bottom: 40, left: 0, right: 0 },
            }
          );
        }
        const [step, title, sub, fill] = spec;
        return cell(
          [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 20 },
              children: [run(step, { size: 13, bold: true, color: "BAE6FD" })],
            }),
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 20 },
              children: [run(title, { size: 19, bold: true, color: COLOR.white })],
            }),
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 0 },
              children: [run(sub, { size: 15, italics: true, color: "E2E8F0" })],
            }),
          ],
          {
            width: 2200,
            fill,
            borders: allBorders(fill, 4),
            margins: { top: 105, bottom: 105, left: 70, right: 70 },
          }
        );
      }),
    }),
  ],
});

const ongoingBar = new Table({
  width: { size: CONTENT_WIDTH, type: WidthType.DXA },
  layout: TableLayoutType.FIXED,
  columnWidths: [5184, 5184],
  rows: [
    new TableRow({
      children: [
        cell(
          [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 20 },
              children: [run("SMOKE TESTING  •  NEW BUILD CHECK", { size: 15, bold: true, color: COLOR.amberText })],
            }),
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 0 },
              children: [run("Quickly confirms the build is stable enough for full QA testing.", { size: 16, color: COLOR.text })],
            }),
          ],
          {
            width: 5184,
            fill: COLOR.amberBg,
            borders: allBorders("FCD34D", 6),
            margins: { top: 85, bottom: 85, left: 100, right: 100 },
          }
        ),
        cell(
          [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 20 },
              children: [run("REGRESSION TESTING  •  AFTER CHANGES", { size: 15, bold: true, color: COLOR.purpleText })],
            }),
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 0 },
              children: [run("Ensures bug fixes and updates do not break existing features.", { size: 16, color: COLOR.text })],
            }),
          ],
          {
            width: 5184,
            fill: COLOR.purpleBg,
            borders: allBorders("C4B5FD", 6),
            margins: { top: 85, bottom: 85, left: 100, right: 100 },
          }
        ),
      ],
    }),
  ],
});

// Page 2 extra concise practical mapping table so Page 2 feels balanced and insightful
const levelExampleTable = new Table({
  width: { size: CONTENT_WIDTH, type: WidthType.DXA },
  layout: TableLayoutType.FIXED,
  columnWidths: [2050, 2100, 6218],
  rows: [
    new TableRow({
      tableHeader: true,
      children: [
        ["Testing Type", 2050],
        ["Primary Owner", 2100],
        ["E-Commerce Example (Swag Labs / Online Store)", 6218],
      ].map(([h, w]) =>
        cell(
          new Paragraph({
            spacing: { before: 0, after: 0 },
            children: [run(h, { size: 17, bold: true, color: COLOR.white })],
          }),
          {
            width: w,
            fill: COLOR.teal,
            margins: { top: 70, bottom: 70, left: 110, right: 110 },
          }
        )
      ),
    }),
    ...[
      ["Unit Testing", "Developers", "Verify the tax calculation helper returns exact rounded tax for a given subtotal."],
      ["Integration Testing", "Developers / QA", "Verify adding an item from Inventory updates the shared Cart state and header badge count."],
      ["System Testing", "QA Engineers", "Execute a complete user journey from login through sorting, cart review, and checkout completion."],
      ["Acceptance Testing", "Clients / Product Owner", "Confirm the end-to-end checkout flow and order confirmation screen satisfy business requirements."],
      ["Smoke Testing", "QA / CI Pipeline", "After deploying a new build, confirm the login page loads and a standard user can sign in."],
      ["Regression Testing", "QA Engineers (Automated)", "After fixing a sorting bug, re-test login, cart removal, and checkout totals to ensure no side effects."],
    ].map(([t, owner, ex], idx) =>
      new TableRow({
        children: [
          cell(
            new Paragraph({ spacing: { before: 0, after: 0 }, children: [run(t, { size: 17, bold: true, color: COLOR.navy })] }),
            { width: 2050, fill: idx % 2 === 0 ? COLOR.white : COLOR.rowAlt, margins: { top: 70, bottom: 70, left: 110, right: 90 } }
          ),
          cell(
            new Paragraph({ spacing: { before: 0, after: 0 }, children: [run(owner, { size: 16, color: COLOR.muted })] }),
            { width: 2100, fill: idx % 2 === 0 ? COLOR.white : COLOR.rowAlt, margins: { top: 70, bottom: 70, left: 100, right: 90 } }
          ),
          cell(
            new Paragraph({ spacing: { before: 0, after: 0, line: 235 }, children: [run(ex, { size: 17 })] }),
            { width: 6218, fill: idx % 2 === 0 ? COLOR.white : COLOR.rowAlt, margins: { top: 70, bottom: 70, left: 110, right: 110 } }
          ),
        ],
      })
    ),
  ],
});

// Page 3: 8 Features of saucedemo.com
const features = [
  [
    "1",
    "User Authentication & Test Accounts",
    "Login form supporting standard login validation (empty/invalid credential errors) plus dedicated built-in test profiles (standard_user, locked_out_user, problem_user, performance_glitch_user, error_user, and visual_user) sharing password secret_sauce.",
    "Functional, Negative & Performance",
  ],
  [
    "2",
    "Product Catalog (Inventory Grid)",
    "Displays Swag Labs merchandise in a clean responsive catalog, showing each item’s image, title, concise description, unit price, and a dynamic Add to Cart / Remove action button.",
    "Functional & Visual UI",
  ],
  [
    "3",
    "Product Sorting Dropdown",
    "Interactive dropdown filter allowing shoppers to dynamically reorder the product list by Name (A to Z, Z to A) and by Price (low to high, high to low).",
    "Functional & Data Accuracy",
  ],
  [
    "4",
    "Product Detail View",
    "Clicking any product title or image opens its dedicated detail page with a larger product photo, full description, pricing, Add to Cart / Remove toggle, and Back to Products navigation link.",
    "Functional & Navigation",
  ],
  [
    "5",
    "Shopping Cart & Live Badge Counter",
    "Persistent header cart icon that updates a numeric badge counter in real time as items are added or removed, opening a cart summary page to review or remove selected items.",
    "State Management & Integration",
  ],
  [
    "6",
    "Multi-Step Checkout Workflow",
    "Three-stage purchase flow: (1) Your Information form with First Name, Last Name, and Postal Code validation; (2) Checkout Overview displaying payment info, shipping info, item total, tax, and final total; and (3) Order Confirmation screen.",
    "End-to-End & Boundary Validation",
  ],
  [
    "7",
    "Hamburger Slide-Out Navigation Menu",
    "Collapsible sidebar menu accessible from authenticated pages providing quick navigation links to All Items, About (external Sauce Labs site), Logout, and Reset App State.",
    "Usability & Cross-Page Navigation",
  ],
  [
    "8",
    "Reset App State & Session Logout",
    "Utility actions inside the side menu that clear the cart and restore default session state without closing the browser, or securely terminate the active user session and return to the login screen.",
    "Session & Regression Readiness",
  ],
];

const featuresTable = new Table({
  width: { size: CONTENT_WIDTH, type: WidthType.DXA },
  layout: TableLayoutType.FIXED,
  columnWidths: [520, 2250, 5698, 1900],
  rows: [
    new TableRow({
      tableHeader: true,
      children: [
        ["#", 520],
        ["Feature Name", 2250],
        ["Description", 5698],
        ["Primary Test Focus", 1900],
      ].map(([h, w], i) =>
        cell(
          new Paragraph({
            alignment: i === 0 || i === 3 ? AlignmentType.CENTER : AlignmentType.LEFT,
            spacing: { before: 0, after: 0 },
            children: [run(h, { size: 17, bold: true, color: COLOR.white })],
          }),
          {
            width: w,
            fill: COLOR.navy,
            margins: { top: 75, bottom: 75, left: 85, right: 85 },
          }
        )
      ),
    }),
    ...features.map(([num, name, desc, focus], idx) =>
      new TableRow({
        children: [
          cell(
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 0 },
              children: [run(num, { size: 17, bold: true, color: COLOR.teal })],
            }),
            { width: 520, fill: idx % 2 === 0 ? COLOR.white : COLOR.rowAlt, margins: { top: 70, bottom: 70, left: 60, right: 60 } }
          ),
          cell(
            new Paragraph({
              spacing: { before: 0, after: 0, line: 225 },
              children: [run(name, { size: 17, bold: true, color: COLOR.navy })],
            }),
            { width: 2250, fill: idx % 2 === 0 ? COLOR.white : COLOR.rowAlt, margins: { top: 70, bottom: 70, left: 95, right: 85 } }
          ),
          cell(
            new Paragraph({
              alignment: AlignmentType.LEFT,
              spacing: { before: 0, after: 0, line: 225 },
              children: [run(desc, { size: 16, color: COLOR.text })],
            }),
            { width: 5698, fill: idx % 2 === 0 ? COLOR.white : COLOR.rowAlt, margins: { top: 70, bottom: 70, left: 95, right: 95 } }
          ),
          cell(
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { before: 0, after: 0, line: 215 },
              children: [run(focus, { size: 15, bold: true, color: COLOR.teal })],
            }),
            { width: 1900, fill: idx % 2 === 0 ? COLOR.tealLight : COLOR.slateBg, margins: { top: 70, bottom: 70, left: 65, right: 65 } }
          ),
        ],
      })
    ),
  ],
});

// Callout helper
function calloutBox(title, bodyChildren, fill = COLOR.tealLight, accent = COLOR.teal) {
  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    columnWidths: [CONTENT_WIDTH],
    rows: [
      new TableRow({
        children: [
          cell(
            [
              new Paragraph({
                spacing: { before: 0, after: 35 },
                children: [run(title, { size: 18, bold: true, color: COLOR.navy })],
              }),
              new Paragraph({
                alignment: AlignmentType.JUSTIFIED,
                spacing: { before: 0, after: 0, line: 250 },
                children: Array.isArray(bodyChildren) ? bodyChildren : [run(bodyChildren, { size: 17 })],
              }),
            ],
            {
              width: CONTENT_WIDTH,
              fill,
              borders: {
                top: thinBorder(COLOR.borderLight, 4),
                bottom: thinBorder(COLOR.borderLight, 4),
                right: thinBorder(COLOR.borderLight, 4),
                left: { style: BorderStyle.SINGLE, size: 24, color: accent },
              },
              margins: { top: 95, bottom: 95, left: 160, right: 150 },
            }
          ),
        ],
      }),
    ],
  });
}

// ── Assemble Document ────────────────────────────────────────────────────────
const doc = new Document({
  creator: "Swapnil Maurya",
  title: "Week 1 — Testing Basics (Task 1 of 4)",
  description: "YuvaIntern Software Testing Winter Internship — Week 1 Report by Swapnil Maurya",
  styles: {
    default: {
      document: {
        run: { font: FONT, size: 20, color: COLOR.text },
      },
    },
  },
  sections: [
    {
      properties: {
        titlePage: true,
        page: {
          size: { width: 12240, height: 15840 },
          margin: {
            top: MARGIN_TB,
            bottom: 780,
            left: MARGIN_LR,
            right: MARGIN_LR,
            header: 360,
            footer: 360,
          },
        },
      },
      headers: {
        first: new Header({ children: [new Paragraph({ children: [] })] }),
        default: new Header({
          children: [
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              spacing: { after: 60 },
              border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: COLOR.borderLight, space: 3 } },
              children: [
                run("Swapnil Maurya  •  Software Testing Winter Internship", { size: 15, bold: true, color: COLOR.navy }),
                run("  |  Week 1 — Testing Basics", { size: 15, color: COLOR.muted }),
              ],
            }),
          ],
        }),
      },
      footers: {
        first: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              border: { top: { style: BorderStyle.SINGLE, size: 4, color: COLOR.borderLight, space: 3 } },
              children: [
                run("YuvaIntern — Software Testing Winter Internship  •  Page ", { size: 15, color: COLOR.muted }),
                new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 15, bold: true, color: COLOR.navy }),
                run(" of ", { size: 15, color: COLOR.muted }),
                new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: 15, bold: true, color: COLOR.navy }),
              ],
            }),
          ],
        }),
        default: new Footer({
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              border: { top: { style: BorderStyle.SINGLE, size: 4, color: COLOR.borderLight, space: 3 } },
              children: [
                run("YuvaIntern — Software Testing Winter Internship  •  Page ", { size: 15, color: COLOR.muted }),
                new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 15, bold: true, color: COLOR.navy }),
                run(" of ", { size: 15, color: COLOR.muted }),
                new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: 15, bold: true, color: COLOR.navy }),
              ],
            }),
          ],
        }),
      },
      children: [
        // ═════════════════════════════ PAGE 1 ═════════════════════════════
        headerBar,
        metaStrip,

        sectionHeading("01", "Introduction: Why Software Is Tested", 170),
        bodyPara([
          run(
            "Software testing is the structured process of evaluating an application to identify defects, verify that it meets business and user requirements, and build confidence before release. Catching issues early in the Software Development Life Cycle (SDLC) significantly lowers fix costs, prevents production outages, protects user data, and improves overall usability. By combining complementary testing methods—manual and automated, functional and non-functional—engineering teams deliver software that is reliable, secure, and fit for purpose.",
            { size: 19 }
          ),
        ], { after: 60 }),

        sectionHeading("02", "Online Articles Reviewed", 160),
        bodyPara([
          run("Two authoritative online guides were reviewed to build a clear foundation across testing execution methods, categories, and levels:", { size: 18, color: COLOR.muted }),
        ], { after: 75 }),
        articlesTable,

        sectionHeading("03", "Core Testing Comparisons (~150 Words)", 170),
        bodyPara([
          run("Manual vs. Automation Testing: ", { size: 19, bold: true, color: COLOR.navy }),
          run(manualVsAutoPara.replace(/^Manual testing /, "Manual testing "), { size: 19 }),
        ], { after: 95, line: 278 }),
        bodyPara([
          run("Functional vs. Non-Functional Testing: ", { size: 19, bold: true, color: COLOR.navy }),
          run(funcVsNonFuncPara, { size: 19 }),
        ], { after: 80, line: 278 }),

        new Paragraph({
          alignment: AlignmentType.RIGHT,
          spacing: { before: 0, after: 105 },
          children: [
            run(`Explanation word count: ${req1WordCount} words (excluding headings and table summary)`, {
              size: 15,
              italics: true,
              color: COLOR.muted,
            }),
          ],
        }),

        new Paragraph({
          spacing: { before: 40, after: 65 },
          children: [run("Quick Comparison Summary", { size: 18, bold: true, color: COLOR.navy })],
        }),
        comparisonMatrix,

        // ═════════════════════════════ PAGE 2 ═════════════════════════════
        new Paragraph({ children: [new PageBreak()] }),

        sectionHeading("04", "Key Levels and Types of Software Testing", 60),
        bodyPara([
          run(
            "Modern quality assurance combines four progressive testing levels (moving from individual code units to full user acceptance) with build-verification and change-verification checks. Below is a concise one-to-two-line summary of each required testing type:",
            { size: 19 }
          ),
        ], { after: 115 }),

        testingTypesTable,

        new Paragraph({
          spacing: { before: 170, after: 65 },
          children: [run("How the Six Testing Types Fit Together in a Release Cycle", { size: 20, bold: true, color: COLOR.navy })],
        }),
        bodyPara([
          run(
            "Testing progresses from small, fast checks written close to the code toward broad end-to-end validation. Meanwhile, smoke and regression testing act as ongoing safeguards whenever a new build arrives or code is modified:",
            { size: 18, color: COLOR.muted }
          ),
        ], { after: 80 }),

        progressionDiagram,
        new Paragraph({ spacing: { before: 60, after: 0 }, children: [] }),
        ongoingBar,

        new Paragraph({
          spacing: { before: 170, after: 65 },
          children: [run("Practical Application Mapping (E-Commerce Store Example)", { size: 20, bold: true, color: COLOR.navy })],
        }),
        levelExampleTable,

        new Paragraph({ spacing: { before: 115, after: 0 }, children: [] }),
        calloutBox(
          "Key Insight: Complementary Safeguards",
          [
            run(
              "No single testing type guarantees software quality on its own. Fast unit and smoke tests catch obvious defects within seconds, integration and system tests confirm cross-module workflows function reliably, regression tests protect existing features as the product evolves, and acceptance testing validates that the finished product genuinely solves the user’s problem.",
              { size: 17 }
            ),
          ]
        ),

        // ═════════════════════════════ PAGE 3 ═════════════════════════════
        new Paragraph({ children: [new PageBreak()] }),

        sectionHeading("05", "Selected Public Website: Swag Labs (SauceDemo)", 60),
        calloutBox(
          "Target Application Overview",
          [
            run("Website: ", { size: 18, bold: true, color: COLOR.navy }),
            link("https://www.saucedemo.com/", "https://www.saucedemo.com/", 18),
            run(
              "   •   Hosted by Sauce Labs, Swag Labs is a purpose-built demo e-commerce application designed specifically for practicing manual QA, UI automation (Selenium, Playwright, Cypress), visual regression, and error-handling scenarios. It supports multiple pre-configured accounts—including healthy, locked-out, buggy, slow, error-prone, and visually broken profiles—making it ideal for structured internship exercises.",
              { size: 17 }
            ),
          ]
        ),

        new Paragraph({
          spacing: { before: 145, after: 75 },
          children: [run("Eight Key Features Identified on saucedemo.com", { size: 20, bold: true, color: COLOR.navy })],
        }),
        featuresTable,

        new Paragraph({ spacing: { before: 105, after: 0 }, children: [] }),
        calloutBox(
          "Suggested Next-Week Practice Scope",
          [
            run(
              "Using these eight features as a baseline test inventory, Week 2 can focus on authoring positive and negative manual test cases (such as invalid login, locked-out user messaging, price sorting verification, empty checkout field errors, and tax/total accuracy). In later weeks, high-value repetitive flows—login, sorting, cart badge updates, and end-to-end checkout—make ideal candidates for automated regression scripts.",
              { size: 17 }
            ),
          ],
          COLOR.slateBg,
          COLOR.navy
        ),

        sectionHeading("06", "Conclusion & Key Takeaways", 180),
        bodyPara([
          run(
            "Completing Week 1 clarified both the purpose and mechanics of software testing. Effective QA balances human intuition (manual and exploratory checks) with speed and repeatability (automated suites), while evaluating both functional accuracy and non-functional quality attributes like speed and security. Mapping the six core testing types onto a concrete target website—Swag Labs (saucedemo.com)—bridged foundational concepts directly to practical, testable e-commerce features ready for upcoming test-case design and automation tasks.",
            { size: 18 }
          ),
        ], { after: 60, line: 265 }),

        sectionHeading("07", "References & Project Repository", 150),
        ...[
          ["GeeksforGeeks. ", "Manual Testing vs Automated Testing. ", "https://www.geeksforgeeks.org/software-testing/software-engineering-differences-between-manual-and-automation-testing/"],
          ["Atlassian. ", "The different types of testing in software. ", "https://www.atlassian.com/continuous-delivery/software-testing/types-of-software-testing"],
          ["Sauce Labs. ", "Swag Labs Demo E-Commerce Application (SauceDemo). ", "https://www.saucedemo.com/"],
          ["GitHub Repository. ", "Swapnil Maurya — Software Testing Winter Internship (Week-1). ", WEEK1_URL],
        ].map(([org, title, url], i) =>
          new Paragraph({
            spacing: { before: 20, after: 45, line: 230 },
            indent: { left: 260, hanging: 200 },
            children: [
              run(`${i + 1}.  `, { size: 16, bold: true, color: COLOR.teal }),
              run(org, { size: 16, bold: true, color: COLOR.navy }),
              run(title, { size: 16, italics: true, color: COLOR.text }),
              link(url, url, 15),
            ],
          })
        ),
      ],
    },
  ],
});

// ── Save .docx ───────────────────────────────────────────────────────────────
const outPath = path.join(__dirname, "Week1_Testing_Basics_Report.docx");
Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(outPath, buf);
  console.log(`Generated: ${outPath} (${buf.length} bytes)`);
});
