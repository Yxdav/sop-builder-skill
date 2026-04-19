#!/usr/bin/env node
/**
 * SOP Generator Script
 * Accepts a JSON string as the first CLI argument and produces a formatted .docx file.
 *
 * Usage:
 *   node generate_sop.js '<json_string>'
 *
 * Expected JSON shape:
 * {
 *   "title": string,
 *   "purpose": string[],          // 1-5 sentences
 *   "inputs": string[],           // bullet list items
 *   "steps": [{
 *     "headline": string,
 *     "nav": string[],            // optional — navigation path, e.g. ["Business Settings", "People"]
 *     "body": string,             // optional — text description of the step
 *     "image": string             // optional — absolute path to a PNG or JPG screenshot
 *   }],                           // max 8 steps; each step needs at least one of nav/body/image
 *   "outputs": string[],          // bullet list items
 *   "faqs": [{ "question": string, "answer": string }]
 * }
 */

const fs = require("fs");
const path = require("path");
const { imageSize } = require("image-size");

const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  ImageRun,
  AlignmentType,
  LevelFormat,
  BorderStyle,
  ShadingType,
  ExternalHyperlink,
} = require("docx");

// Max image width in pixels at 96 DPI to fit within 6.5" content area (leaving a little room)
const MAX_IMG_WIDTH_PX = 580;

// ─── Parse input ───────────────────────────────────────────────────────────────
const raw = process.argv[2];
if (!raw) {
  console.error("Usage: node generate_sop.js '<json_string>'");
  process.exit(1);
}

let sop;
try {
  sop = JSON.parse(raw);
} catch (e) {
  console.error("Invalid JSON input:", e.message);
  process.exit(1);
}

const { title, purpose, inputs, steps, outputs, faqs } = sop;

// ─── Constants ─────────────────────────────────────────────────────────────────
const FONT = "Arial";
const OUTPUT_DIR = process.cwd();

// DXA units: 1440 = 1 inch
const PAGE_WIDTH = 12240;   // 8.5"
const PAGE_HEIGHT = 15840;  // 11"
const MARGIN = 1440;        // 1"

// Spacing helpers (twips)
const SP_BEFORE_SECTION = 320;  // space before a major section header
const SP_AFTER_HEADER = 80;     // space after a section header
const SP_AFTER_PARA = 120;      // space after body paragraph
const SP_AFTER_STEP = 200;      // space after the last line of a step

// ─── Helpers ───────────────────────────────────────────────────────────────────

/**
 * Parse body text into TextRun / ExternalHyperlink children.
 * Supports [label](url) markdown-style links → rendered blue + underlined.
 */
function parseBodyText(text, size = 24) {
  const runs = [];
  const linkRegex = /\[([^\]]+)\]\((https?:\/\/[^)]+)\)/g;
  let lastIndex = 0;
  let match;
  while ((match = linkRegex.exec(text)) !== null) {
    if (match.index > lastIndex) {
      runs.push(new TextRun({ text: text.slice(lastIndex, match.index), size, font: FONT }));
    }
    runs.push(
      new ExternalHyperlink({
        link: match[2],
        children: [
          new TextRun({ text: match[1], size, font: FONT, color: "0563C1", underline: {} }),
        ],
      })
    );
    lastIndex = match.index + match[0].length;
  }
  if (lastIndex < text.length) {
    runs.push(new TextRun({ text: text.slice(lastIndex), size, font: FONT }));
  }
  return runs;
}

/** Thin bottom border paragraph border for section headers */
const sectionBorder = {
  bottom: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC", space: 4 },
};

/** Section header paragraph (Purpose / Procedure / Outputs / FAQs) */
function sectionHeader(text) {
  return new Paragraph({
    spacing: { before: SP_BEFORE_SECTION, after: SP_AFTER_HEADER },
    border: sectionBorder,
    children: [
      new TextRun({
        text,
        bold: true,
        size: 28,       // 14pt (size is in half-points)
        font: FONT,
      }),
    ],
  });
}

/** Sub-header (Inputs, Step N.) */
function subHeader(text, spaceBefore = 200) {
  return new Paragraph({
    spacing: { before: spaceBefore, after: 80 },
    children: [
      new TextRun({
        text,
        bold: true,
        size: 24,       // 12pt
        font: FONT,
      }),
    ],
  });
}

/** Regular body paragraph — supports [label](url) markdown links rendered as blue hyperlinks */
function bodyPara(text, spaceAfter = SP_AFTER_PARA) {
  return new Paragraph({
    spacing: { after: spaceAfter },
    children: parseBodyText(text),
  });
}

/** Bullet list item */
function bulletItem(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { after: 80 },
    children: [
      new TextRun({
        text,
        size: 24,
        font: FONT,
      }),
    ],
  });
}

/** Step headline: "Step N. Headline text" — headline portion is bold */
function stepHeadline(n, headline) {
  return new Paragraph({
    spacing: { before: 160, after: 80 },
    children: [
      new TextRun({
        text: `Step ${n}. `,
        bold: true,
        size: 24,
        font: FONT,
      }),
      new TextRun({
        text: headline,
        bold: true,
        size: 24,
        font: FONT,
      }),
    ],
  });
}

/**
 * Navigation breadcrumb: Business Settings › People › Invite people
 * Renders with a light blue tint background, bold blue segments, gray arrows.
 */
function navBreadcrumb(segments, spaceAfter = SP_AFTER_PARA) {
  const children = [];
  // Small indent spacer
  children.push(new TextRun({ text: " ", size: 22, font: FONT }));
  segments.forEach((seg, i) => {
    children.push(
      new TextRun({ text: seg, bold: true, color: "1F5C9E", size: 22, font: FONT })
    );
    if (i < segments.length - 1) {
      children.push(
        new TextRun({ text: "  →  ", color: "AAAAAA", size: 22, font: FONT })
      );
    }
  });
  children.push(new TextRun({ text: " ", size: 22, font: FONT }));
  return new Paragraph({
    spacing: { before: 60, after: spaceAfter },
    shading: { fill: "EBF3FB", type: ShadingType.CLEAR },
    children,
  });
}

/** FAQ question line */
function faqQuestion(text) {
  return new Paragraph({
    spacing: { before: 160, after: 60 },
    children: [
      new TextRun({
        text,
        bold: true,
        size: 24,
        font: FONT,
      }),
    ],
  });
}

/** FAQ answer line — supports [label](url) markdown links */
function faqAnswer(text) {
  return new Paragraph({
    spacing: { after: 120 },
    children: parseBodyText(text),
  });
}

// ─── Build document children ───────────────────────────────────────────────────
const children = [];

// Title
children.push(
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 240 },
    children: [
      new TextRun({
        text: title,
        bold: true,
        size: 36,   // 18pt
        font: FONT,
      }),
    ],
  })
);

// ── Purpose ──
children.push(sectionHeader("Purpose"));
for (const sentence of purpose) {
  children.push(bodyPara(sentence));
}

// ── Procedure ──
children.push(sectionHeader("Procedure"));

// Inputs sub-header
children.push(subHeader("Inputs"));
for (const item of inputs) {
  children.push(bulletItem(item));
}

// Steps
for (let i = 0; i < steps.length; i++) {
  const step = steps[i];
  const isLast = i === steps.length - 1;

  children.push(stepHeadline(i + 1, step.headline));

  const hasMore = step.body || step.image;

  // Optional nav breadcrumb
  if (step.nav && step.nav.length > 0) {
    children.push(navBreadcrumb(step.nav, hasMore ? 60 : (isLast ? SP_AFTER_STEP : SP_AFTER_PARA)));
  }

  // Optional text body
  if (step.body) {
    children.push(bodyPara(step.body, step.image ? 80 : (isLast ? SP_AFTER_STEP : SP_AFTER_PARA)));
  }

  // Optional image
  if (step.image) {
    const imgPath = step.image.replace(/\//g, "\\");

    if (!fs.existsSync(imgPath)) {
      console.warn(`⚠️  Image not found, skipping: ${imgPath}`);
    } else {
      const imgBuffer = fs.readFileSync(imgPath);
      const ext = path.extname(imgPath).toLowerCase().replace(".", "");
      const type = ext === "jpg" ? "jpeg" : ext;

      const dims = imageSize(imgPath);
      const scale = Math.min(1, MAX_IMG_WIDTH_PX / dims.width);
      const width = Math.round(dims.width * scale);
      const height = Math.round(dims.height * scale);

      children.push(
        new Paragraph({
          spacing: { before: 60, after: isLast ? SP_AFTER_STEP : SP_AFTER_PARA },
          children: [
            new ImageRun({
              type,
              data: imgBuffer,
              transformation: { width, height },
              altText: {
                title: `Step ${i + 1} screenshot`,
                description: step.headline,
                name: `step${i + 1}`,
              },
            }),
          ],
        })
      );
    }
  }
}

// ── Outputs ──
children.push(sectionHeader("Outputs"));
for (const item of outputs) {
  children.push(bulletItem(item));
}

// ── FAQs ──
children.push(sectionHeader("FAQs"));
for (const faq of faqs) {
  children.push(faqQuestion(faq.question));
  children.push(faqAnswer(faq.answer));
}

// ─── Assemble document ─────────────────────────────────────────────────────────
const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [
          {
            level: 0,
            format: LevelFormat.BULLET,
            text: "\u2022",
            alignment: AlignmentType.LEFT,
            style: {
              paragraph: {
                indent: { left: 720, hanging: 360 },
              },
            },
          },
        ],
      },
    ],
  },
  sections: [
    {
      properties: {
        page: {
          size: { width: PAGE_WIDTH, height: PAGE_HEIGHT },
          margin: {
            top: MARGIN,
            right: MARGIN,
            bottom: MARGIN,
            left: MARGIN,
          },
        },
      },
      children,
    },
  ],
});

// ─── Derive filename ───────────────────────────────────────────────────────────
function toFilename(t) {
  return (
    t
      .toLowerCase()
      .replace(/[^a-z0-9\s]/g, "")   // strip punctuation
      .trim()
      .replace(/\s+/g, "_")
    + "_sop.docx"
  );
}

const filename = toFilename(title);
const outputPath = path.join(OUTPUT_DIR, filename);

// ─── Write file ────────────────────────────────────────────────────────────────
Packer.toBuffer(doc)
  .then((buffer) => {
    fs.writeFileSync(outputPath, buffer);
    console.log(`✅ SOP saved to: ${outputPath}`);
  })
  .catch((err) => {
    console.error("Failed to generate document:", err.message);
    process.exit(1);
  });
