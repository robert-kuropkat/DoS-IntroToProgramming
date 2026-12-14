// =========================================================================
// SLHE "Video Game Creation" course - shared fillable-PDF Test Plan builder.
// Single source of truth for turning the SAME structured row data every
// engine's build_<engine>_test_plan.js already assembles (for the printable
// Word/PDF) into a real AcroForm PDF: actual checkbox/radio/text widgets a
// tester can click and type into on-screen (Acrobat, Preview, Chrome's PDF
// viewer, etc.), save, and hand back - no printing required.
//
// This is NOT a copy of the branded Word layout. It's a purpose-built, from-
// scratch PDF (via pdf-lib) so every field lines up exactly where it's
// drawn - no fragile coordinate-matching against LibreOffice's rendering of
// the Word doc. Keep the Word/PDF pair as the printable version; this is the
// digital-fill companion, built from identical content so they never drift.
//
// Usage (see build_unity_test_plan.js for the reference integration):
//   const { buildFillableTestPlanPdf } = require("./fillable_test_plan_lib.js");
//   await buildFillableTestPlanPdf(outputPath, {
//     title: "Unity (C#) - Manual Play Test Plan",
//     subtitle: "Semester 1 Capstone - Code Complete Checklist",
//     intro: ["paragraph one...", "paragraph two..."],
//     sections: [
//       { title: "0. Prerequisites - Setup Checklist", intro: "...", rows: [
//           { title: "No Console Errors or Warnings", flags: ["BUG"],
//             steps: ["line 1", "line 2"], expected: ["item one", "item two"] },
//           ...
//       ]},
//       ...
//     ],
//   });
// =========================================================================
const { PDFDocument, StandardFonts, rgb } = require("pdf-lib");

const PAGE_W = 612, PAGE_H = 792;          // US Letter, points
const MARGIN = 40;
const CONTENT_W = PAGE_W - MARGIN * 2;
const NAVY = rgb(0x16 / 255, 0x30 / 255, 0x5C / 255);
const NAVY2 = rgb(0x1C / 255, 0x4A / 255, 0x86 / 255);
const GOLD_TEXT = rgb(0x8A / 255, 0x6D / 255, 0x1E / 255);
const MUTE = rgb(0x55 / 255, 0x55 / 255, 0x55 / 255);
const LINE = rgb(0.8, 0.8, 0.8);
const ROW_ALT = rgb(0.953, 0.965, 0.98);

const FLAG_LABEL = {
  IDE: "IDE ONLY", BUG: "REGRESSION", EYES: "2 TESTERS", FAST: "FAST",
};

// WinAnsi (the standard-14 font encoding pdf-lib uses here) can't encode a
// lot of the glyphs the Word doc's content strings use for visual flair
// (checkbox/arrow/icon characters, smart quotes, em dashes) - strip/
// transliterate those to plain ASCII equivalents before measuring/drawing.
// Also strips a leading "☐ " checklist marker, since expected-result items
// get a REAL checkbox form field drawn next to them here instead.
function sanitize(text) {
  return String(text)
    .replace(/^\s*☐\s*/, "")
    .replace(/[☐☑✓✔]/g, "")
    .replace(/[▶►]/g, ">")
    .replace(/[↻↺]/g, "~")
    .replace(/[◎●○]/g, "*")
    .replace(/[◆◇]/g, "*")
    .replace(/[•·]/g, "-")
    .replace(/[–—]/g, "-")
    .replace(/[‘’]/g, "'")
    .replace(/[“”]/g, '"')
    .replace(/…/g, "...")
    .replace(/[^\x00-\x7E]/g, ""); // final safety net: drop anything else non-ASCII
}

function wrap(text, font, size, maxWidth) {
  const words = sanitize(text).split(/\s+/);
  const lines = [];
  let cur = "";
  for (const w of words) {
    const test = cur ? cur + " " + w : w;
    if (font.widthOfTextAtSize(test, size) > maxWidth && cur) {
      lines.push(cur);
      cur = w;
    } else {
      cur = test;
    }
  }
  if (cur) lines.push(cur);
  return lines;
}

async function buildFillableTestPlanPdf(outputPath, spec) {
  const doc = await PDFDocument.create();
  doc.setTitle(spec.title);
  doc.setSubject(spec.subtitle || "");
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const bold = await doc.embedFont(StandardFonts.HelveticaBold);
  const italic = await doc.embedFont(StandardFonts.HelveticaOblique);
  const form = doc.getForm();

  let page = doc.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;
  let fieldSeq = 0;
  const nextName = (base) => `${base}.${fieldSeq++}`;

  function newPage() {
    page = doc.addPage([PAGE_W, PAGE_H]);
    y = PAGE_H - MARGIN;
  }
  function ensureSpace(h) {
    if (y - h < MARGIN) newPage();
  }
  function drawText(text, x, size, f, color, maxWidth) {
    const lines = maxWidth ? wrap(text, f, size, maxWidth) : [sanitize(text)];
    for (const line of lines) {
      ensureSpace(size + 4);
      page.drawText(line, { x, y: y - size, size, font: f, color });
      y -= size + 4;
    }
    return lines.length;
  }
  function hr() {
    ensureSpace(10);
    page.drawLine({ start: { x: MARGIN, y: y - 2 }, end: { x: PAGE_W - MARGIN, y: y - 2 }, thickness: 1, color: LINE });
    y -= 10;
  }
  function checkbox(name, x, yTop, size = 11) {
    const cb = form.createCheckBox(nextName(name));
    cb.addToPage(page, { x, y: yTop - size, width: size, height: size, borderWidth: 1 });
    return cb;
  }
  function textField(name, x, yTop, w, h = 16, multiline = false, fontSize = 10) {
    const tf = form.createTextField(nextName(name));
    if (multiline) tf.enableMultiline();
    // addToPage must run first - it's what creates the field's /DA (default
    // appearance) entry that setFontSize() then edits. Calling setFontSize
    // before addToPage throws (no /DA yet); leaving it unset at all is what
    // made pdf-lib auto-size the font to fill the whole box height.
    tf.addToPage(page, { x, y: yTop - h, width: w, height: h, borderWidth: 1, font });
    tf.setFontSize(fontSize);
    tf.updateAppearances(font);
    return tf;
  }

  // --- Title block ---
  drawText(spec.title, MARGIN, 20, bold, NAVY);
  if (spec.subtitle) drawText(spec.subtitle, MARGIN, 13, font, NAVY2);
  drawText("VIDEO GAME CREATION", MARGIN, 9, bold, GOLD_TEXT);
  y -= 6;
  hr();

  // --- Tester info strip ---
  // A labeled field is drawn as: label text, then the field box directly
  // below it, both starting from the SAME yTop and both lowering `y` by the
  // same total amount - so pairs placed side-by-side stay vertically aligned
  // no matter which one's drawText/textField call runs first.
  function labeledField(name, label, x, w) {
    const top = y;
    page.drawText(sanitize(label), { x, y: top - 9, size: 9, font: bold, color: MUTE });
    textField(name, x, top - 11, w, 16);
    return top;
  }
  const half = (CONTENT_W - 20) / 2;
  let rowTopY = y;
  labeledField("tester.name", "Tester Name", MARGIN, half);
  y = rowTopY;
  labeledField("tester.date", "Date", MARGIN + half + 20, half);
  y = rowTopY - 11 - 16 - 10;
  rowTopY = y;
  labeledField("tester.build", "Build / Engine Version", MARGIN, half);
  y = rowTopY;
  labeledField("tester.platform", "Platform Tested (Editor/Build)", MARGIN + half + 20, half);
  y = rowTopY - 11 - 16 - 10;
  hr();

  // --- Intro paragraphs ---
  if (spec.intro) {
    for (const para of spec.intro) {
      drawText(para, MARGIN, 9, italic, MUTE, CONTENT_W);
      y -= 4;
    }
    y -= 6;
    hr();
  }

  // --- Sections ---
  for (const section of spec.sections) {
    ensureSpace(40);
    // Capture the title's top BEFORE drawing it (drawText mutates y as it
    // goes), so the two checkbox+label pairs can be placed on that same
    // baseline instead of chasing wherever y ends up after each draw call -
    // that mismatch was why "All Pass"/"Had Failures" drifted below and
    // right of their checkboxes previously.
    const titleTop = y;
    drawText(section.title, MARGIN, 14, bold, NAVY);
    const labelBaseline = titleTop - 10; // vertically centered against the 14pt title text
    checkbox("section.passAll", PAGE_W - MARGIN - 150, labelBaseline + 9, 10);
    page.drawText("All Pass", { x: PAGE_W - MARGIN - 136, y: labelBaseline, size: 9, font, color: MUTE });
    checkbox("section.hadFail", PAGE_W - MARGIN - 80, labelBaseline + 9, 10);
    page.drawText("Had Failures", { x: PAGE_W - MARGIN - 66, y: labelBaseline, size: 9, font, color: MUTE });
    if (section.intro) drawText(section.intro, MARGIN, 8, italic, MUTE, CONTENT_W);
    y -= 4;

    // Column layout for the row body - fixed so pre-measured wrap widths
    // below always match what's actually drawn (this is what caused the
    // expected-result text to bleed into the Result column previously).
    const numX = MARGIN + 4;
    const stepsX = MARGIN + 36;
    const stepsWrapW = 210;                 // stepsX .. expectedX, with margin
    const expectedX = MARGIN + 260;
    const expectedWrapW = 140;              // expectedX+13 .. resultX, with margin
    const resultX = MARGIN + 420;

    section.rows.forEach((row, ri) => {
      const fill = ri % 2 ? ROW_ALT : null;
      // Pre-measure: wrapped step/expected lines to know row height
      const stepsLines = (Array.isArray(row.steps) ? row.steps : [row.steps])
        .flatMap(t => wrap(t, font, 8.5, stepsWrapW));
      const expectedItems = Array.isArray(row.expected) ? row.expected : [row.expected];
      const expectedLineGroups = expectedItems.map(t => wrap(t, font, 8.5, expectedWrapW));
      const expectedLines = expectedLineGroups.reduce((a, g) => a + g.length, 0);
      const rowBodyLines = Math.max(stepsLines.length + 1, expectedLines, 3);
      const rowH = 14 /* title */ + rowBodyLines * 11 + 10;

      ensureSpace(rowH + 4);
      const rowTop = y;
      if (fill) page.drawRectangle({ x: MARGIN, y: rowTop - rowH, width: CONTENT_W, height: rowH, color: fill });

      let ry = rowTop - 12;
      page.drawText(String(row.num), { x: numX, y: ry, size: 9, font: bold, color: NAVY });

      let sy = rowTop - 12;
      page.drawText(sanitize(row.title), { x: stepsX, y: sy, size: 9.5, font: bold, color: NAVY });
      sy -= 11;
      if (row.flags && row.flags.length) {
        const flagText = row.flags.map(f => FLAG_LABEL[f] || f).join("   ");
        page.drawText(flagText, { x: stepsX, y: sy, size: 7, font: bold, color: GOLD_TEXT });
        sy -= 10;
      }
      for (const line of stepsLines) {
        page.drawText(line, { x: stepsX, y: sy, size: 8.5, font, color: rgb(0.15, 0.15, 0.15) });
        sy -= 10.5;
      }

      let ey = rowTop - 12;
      expectedItems.forEach((item, ii) => {
        checkbox("exp", expectedX, ey + 9, 8);
        const lines = expectedLineGroups[ii];
        lines.forEach((line, li) => {
          page.drawText(line, { x: expectedX + 13, y: ey, size: 8.5, font, color: rgb(0.15, 0.15, 0.15) });
          ey -= 10.5;
        });
      });

      let rty = rowTop - 12;
      const rg = form.createRadioGroup(nextName("result"));
      rg.addOptionToPage("Pass", page, { x: resultX, y: rty - 9, width: 9, height: 9 });
      page.drawText("Pass", { x: resultX + 12, y: rty - 8, size: 8, font, color: rgb(0.15, 0.15, 0.15) });
      rty -= 13;
      rg.addOptionToPage("Fail", page, { x: resultX, y: rty - 9, width: 9, height: 9 });
      page.drawText("Fail", { x: resultX + 12, y: rty - 8, size: 8, font, color: rgb(0.15, 0.15, 0.15) });
      rty -= 13;
      rg.addOptionToPage("NA", page, { x: resultX, y: rty - 9, width: 9, height: 9 });
      page.drawText("N/A", { x: resultX + 12, y: rty - 8, size: 8, font, color: MUTE });

      y = rowTop - rowH;
      page.drawLine({ start: { x: MARGIN, y }, end: { x: PAGE_W - MARGIN, y }, thickness: 0.5, color: LINE });
      y -= 2;
    });

    // Tester Comments box for the section
    ensureSpace(54);
    drawText("Tester Comments", MARGIN, 8, bold, NAVY2);
    textField("section.comments", MARGIN, y, CONTENT_W, 44, true, 9);
    y -= 50;
    hr();
  }

  const bytes = await doc.save();
  require("fs").writeFileSync(outputPath, bytes);
  return outputPath;
}

module.exports = { buildFillableTestPlanPdf };
