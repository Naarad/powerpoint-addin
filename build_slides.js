// Build single-slide .pptx fragments — one per slide-library entry.
// Each is inserted by the add-in via PowerPoint.run insertSlidesFromBase64.
//
// Adding a new layout: add an entry to LAYOUTS, run `node build_slides.js`,
// then `python3 encode_slides.py` to refresh src/slides.js.
// New layouts automatically appear in the taskpane library — no other wiring needed.

const pptxgen = require("pptxgenjs");
const fs = require("fs");

// ----------------------------------------------------------------
// DESIGN TOKENS — keep in sync with src/taskpane.html and the brand guide
// ----------------------------------------------------------------
const C = {
  bg: "0A0A0A", surface: "161616", surface2: "1F1F1F",
  border: "2A2A2A", borderHi: "3D3D3D",
  accent: "ED8B1F", text: "FFFFFF", text2: "A8A8A8", text3: "6B6B6B",
  ok: "4ADE80", warn: "F59E0B", alert: "EF4444",
};
const F = { display: "Helvetica Neue", body: "Helvetica", mono: "Consolas" };

// ----------------------------------------------------------------
// MASTER + HELPERS
// ----------------------------------------------------------------
function makePptx() {
  const pptx = new pptxgen();
  pptx.layout = "LAYOUT_WIDE";
  pptx.defineSlideMaster({
    title: "DARK_MASTER",
    background: { color: C.bg },
    objects: [
      { rect: { x: 0.5, y: 7.18, w: 12.33, h: 0.005, fill: { color: C.border } } },
      { text: { text: "THOUGHTRONS  //  CONFIDENTIAL",
        options: { x: 0.5, y: 7.22, w: 4.5, h: 0.25, fontFace: F.mono, fontSize: 7, color: C.text3, valign: "middle" } } },
      { text: { text: "thoughtrons.in",
        options: { x: 7.5, y: 7.22, w: 5.33, h: 0.25, fontFace: F.mono, fontSize: 7, color: C.text3, valign: "middle", align: "right" } } },
    ],
    slideNumber: { x: 12.5, y: 0.25, w: 0.5, h: 0.25, fontFace: F.mono, fontSize: 8, color: C.text3, align: "right" },
  });
  return pptx;
}

function eyebrow(s, x, y, label) {
  s.addShape("rect", { x, y: y + 0.07, w: 0.18, h: 0.04, fill: { color: C.accent }, line: { type: "none" } });
  s.addText(label.toUpperCase(), { x: x + 0.28, y, w: 8, h: 0.25,
    fontFace: F.mono, fontSize: 9, color: C.text2, bold: true, valign: "top" });
}

function header(s, eyebrowLabel, title, opts = {}) {
  eyebrow(s, 0.5, 0.5, eyebrowLabel);
  s.addText(title, { x: 0.5, y: 0.85, w: opts.titleW || 12, h: opts.titleH || 1.4,
    fontFace: F.display, fontSize: opts.size || 40, bold: true, color: C.text, valign: "top" });
}

function card(s, x, y, w, h, opts = {}) {
  s.addShape("rect", { x, y, w, h,
    fill: { color: opts.fill || C.surface },
    line: { color: opts.borderColor || C.border, width: opts.borderWidth || 0.75 } });
  if (opts.accentBar) {
    s.addShape("rect", { x, y, w: 0.04, h, fill: { color: C.accent }, line: { type: "none" } });
  }
}

function kpiTile(s, x, y, w, h, value, label, note, isUp) {
  card(s, x, y, w, h, { accentBar: !!isUp });
  s.addText(label.toUpperCase(), { x: x + 0.25, y: y + 0.2, w: w - 0.4, h: 0.3,
    fontFace: F.mono, fontSize: 9, color: C.text3 });
  s.addText(value, { x: x + 0.25, y: y + 0.45, w: w - 0.4, h: 0.7,
    fontFace: F.display, fontSize: 32, bold: true, color: C.text });
  s.addText(note, { x: x + 0.25, y: y + 1.15, w: w - 0.4, h: 0.3,
    fontFace: F.mono, fontSize: 9, color: isUp === false ? C.text2 : C.ok });
}

function bigNumberBlock(s, x, y, value, label, note) {
  s.addText(value, { x, y, w: 6, h: 1.4, fontFace: F.display, fontSize: 80, bold: true, color: C.accent });
  s.addText(label, { x, y: y + 1.4, w: 6, h: 0.3, fontFace: F.mono, fontSize: 11, color: C.text, bold: true });
  s.addText(note, { x, y: y + 1.7, w: 6, h: 0.3, fontFace: F.body, fontSize: 11, color: C.text2 });
}

function ticks(s, x, y, w, h) {
  // L-shaped corner ticks — defence-tech motif for image placeholders
  const corners = [[x,y,1,1],[x+w,y,-1,1],[x,y+h,1,-1],[x+w,y+h,-1,-1]];
  corners.forEach(([cx, cy, dx, dy]) => {
    s.addShape("line", { x: cx, y: cy, w: 0.2 * dx, h: 0, line: { color: C.accent, width: 1 } });
    s.addShape("line", { x: cx, y: cy, w: 0, h: 0.2 * dy, line: { color: C.accent, width: 1 } });
  });
}

function placeholder(s, x, y, w, h, label = "[ VISUAL ]") {
  card(s, x, y, w, h);
  s.addText(label, { x, y: y + h / 2 - 0.2, w, h: 0.4,
    fontFace: F.mono, fontSize: 11, color: C.text3, align: "center" });
  ticks(s, x, y, w, h);
}

// Banners helper (used by classification slides)
function bannerSlide(s, text, color) {
  s.addShape("rect", { x: 0, y: 0, w: 13.333, h: 0.32, fill: { color }, line: { type: "none" } });
  s.addShape("rect", { x: 0, y: 7.18, w: 13.333, h: 0.32, fill: { color }, line: { type: "none" } });
  s.addText(text, { x: 0, y: 0, w: 13.333, h: 0.32, fontFace: F.mono, fontSize: 10, bold: true,
    color: "0A0A0A", align: "center", valign: "middle" });
  s.addText(text, { x: 0, y: 7.18, w: 13.333, h: 0.32, fontFace: F.mono, fontSize: 10, bold: true,
    color: "0A0A0A", align: "center", valign: "middle" });
  s.addText("Drag these banners onto your slide, then delete this placeholder.", {
    x: 0.5, y: 3.6, w: 12.33, h: 0.4, fontFace: F.body, fontSize: 12, color: C.text3, align: "center", italic: true });
}

// ============================================================
// LAYOUTS — the slide library
// ============================================================
// Each entry is [ category, displayName, builderFn ].
// Category drives grouping in the taskpane library.

const LAYOUTS = [

  // ---------- OPEN ----------
  ["Open", "Cover", "cover", (s) => {
    s.addShape("rect", { x: 0.5, y: 0.55, w: 0.06, h: 0.6, fill: { color: C.accent }, line: { type: "none" } });
    s.addText("CLASSIFICATION  //  INTERNAL", { x: 0.7, y: 0.55, w: 8, h: 0.25,
      fontFace: F.mono, fontSize: 9, color: C.text2, bold: true });
    s.addText("DECK TYPE  /  YEAR", { x: 0.7, y: 0.85, w: 8, h: 0.25,
      fontFace: F.mono, fontSize: 9, color: C.text3 });
    s.addText("Deck title", { x: 0.5, y: 2.6, w: 12.33, h: 2.0,
      fontFace: F.display, fontSize: 64, bold: true, color: C.text, valign: "top" });
    s.addText("Subtitle — replace with your one-line description.", { x: 0.5, y: 4.7, w: 11, h: 0.6,
      fontFace: F.body, fontSize: 20, color: C.text2 });
    s.addShape("line", { x: 0.5, y: 6.15, w: 5.5, h: 0, line: { color: C.border, width: 0.75 } });
    s.addText("PREPARED BY", { x: 0.5, y: 6.25, w: 2, h: 0.22, fontFace: F.mono, fontSize: 8, color: C.text3 });
    s.addText("Author Name", { x: 0.5, y: 6.5, w: 4, h: 0.3, fontFace: F.body, fontSize: 13, color: C.text, bold: true });
    s.addText("DATE", { x: 3.0, y: 6.25, w: 2, h: 0.22, fontFace: F.mono, fontSize: 8, color: C.text3 });
    s.addText("MONTH YEAR", { x: 3.0, y: 6.5, w: 4, h: 0.3, fontFace: F.body, fontSize: 13, color: C.text, bold: true });
  }],

  ["Open", "Cover with hero", "cover_hero", (s) => {
    placeholder(s, 6.6, 0, 6.733, 7.5, "[ HERO IMAGE ]");
    s.addShape("rect", { x: 0, y: 0, w: 6.6, h: 7.5, fill: { color: C.bg }, line: { type: "none" } });
    s.addShape("rect", { x: 0.5, y: 0.55, w: 0.06, h: 0.6, fill: { color: C.accent }, line: { type: "none" } });
    s.addText("CLASSIFICATION  //  INTERNAL", { x: 0.7, y: 0.55, w: 5, h: 0.25,
      fontFace: F.mono, fontSize: 9, color: C.text2, bold: true });
    s.addText("Deck title", { x: 0.5, y: 2.6, w: 6.0, h: 2.4,
      fontFace: F.display, fontSize: 48, bold: true, color: C.text, valign: "top" });
    s.addText("One-line description sits on the dark side.", { x: 0.5, y: 5.0, w: 5.8, h: 0.6,
      fontFace: F.body, fontSize: 16, color: C.text2 });
    s.addText("MONTH YEAR  //  AUTHOR NAME", { x: 0.5, y: 6.5, w: 5.8, h: 0.3,
      fontFace: F.mono, fontSize: 9, color: C.text3 });
  }],

  ["Open", "Agenda", "agenda", (s) => {
    header(s, "// 00  /  Agenda", "Today.");
    const items = [
      ["01", "Topic one", "supporting line for topic one"],
      ["02", "Topic two", "supporting line for topic two"],
      ["03", "Topic three", "supporting line for topic three"],
      ["04", "Topic four", "supporting line for topic four"],
      ["05", "What's next", "Q1 priorities and asks"],
    ];
    items.forEach((it, i) => {
      const y = 2.4 + i * 0.78;
      s.addText(it[0], { x: 0.5, y, w: 1.0, h: 0.7, fontFace: F.mono, fontSize: 28, color: C.accent, bold: true, valign: "top" });
      s.addText(it[1], { x: 1.7, y, w: 5.5, h: 0.4, fontFace: F.display, fontSize: 22, bold: true, color: C.text });
      s.addText(it[2], { x: 1.7, y: y + 0.42, w: 7, h: 0.3, fontFace: F.body, fontSize: 12, color: C.text2 });
      if (i < items.length - 1) s.addShape("line", { x: 0.5, y: y + 0.72, w: 12.33, h: 0, line: { color: C.border, width: 0.5 } });
    });
  }],

  ["Open", "Section divider", "section_divider", (s) => {
    s.addShape("rect", { x: 0.5, y: 3.0, w: 0.06, h: 1.5, fill: { color: C.accent }, line: { type: "none" } });
    s.addText("SECTION  /  00", { x: 0.7, y: 3.0, w: 4, h: 0.3,
      fontFace: F.mono, fontSize: 11, color: C.accent, bold: true });
    s.addText("Section title.", { x: 0.7, y: 3.4, w: 12, h: 1.5,
      fontFace: F.display, fontSize: 64, bold: true, color: C.text });
    s.addText("One short line of supporting context.", { x: 0.7, y: 4.65, w: 10, h: 0.5,
      fontFace: F.body, fontSize: 16, color: C.text2 });
  }],

  ["Open", "Sub-section", "subsection", (s) => {
    s.addShape("rect", { x: 0.5, y: 3.3, w: 0.04, h: 0.9, fill: { color: C.accent }, line: { type: "none" } });
    s.addText("PART  /  00.0", { x: 0.7, y: 3.3, w: 4, h: 0.3,
      fontFace: F.mono, fontSize: 10, color: C.accent, bold: true });
    s.addText("Sub-section title.", { x: 0.7, y: 3.65, w: 12, h: 1.0,
      fontFace: F.display, fontSize: 40, bold: true, color: C.text });
  }],

  // ---------- TELL ----------
  ["Tell", "Big statement", "big_statement", (s) => {
    eyebrow(s, 0.5, 0.5, "// Statement");
    s.addText("First half of the statement, in white,", {
      x: 0.5, y: 2.4, w: 12.33, h: 2.4, fontFace: F.display, fontSize: 48, bold: true,
      color: C.text, lineSpacingMultiple: 1.1, valign: "top" });
    s.addText("second half punches in orange.", {
      x: 0.5, y: 4.5, w: 12.33, h: 1.6, fontFace: F.display, fontSize: 48, bold: true,
      color: C.accent, lineSpacingMultiple: 1.1, valign: "top" });
  }],

  ["Tell", "Two column (text + visual)", "two_column", (s) => {
    header(s, "// 00  /  Topic", "Two-column layout.", { titleW: 8 });
    s.addText("Body paragraph — replace with your supporting copy. Keep it short. Aim for 3-4 sentences max so the slide stays readable from the back of the room.",
      { x: 0.5, y: 2.4, w: 6.0, h: 2.0, fontFace: F.body, fontSize: 14, color: C.text2 });
    const bullets = [
      ["LABEL ONE",   "Detail line that explains the label."],
      ["LABEL TWO",   "Detail line that explains the label."],
      ["LABEL THREE", "Detail line that explains the label."],
      ["LABEL FOUR",  "Detail line that explains the label."],
    ];
    bullets.forEach((b, i) => {
      const y = 4.5 + i * 0.5;
      s.addText(b[0], { x: 0.5, y, w: 2.0, h: 0.3, fontFace: F.mono, fontSize: 10, color: C.accent, bold: true });
      s.addText(b[1], { x: 2.6, y, w: 4.3, h: 0.3, fontFace: F.body, fontSize: 12, color: C.text });
    });
    placeholder(s, 7.2, 2.0, 5.6, 4.7);
  }],

  ["Tell", "Three pillars", "three_pillars", (s) => {
    header(s, "// 00  /  Pillars", "Three pillars.");
    const pillars = [
      { num: "01", title: "PILLAR ONE",   body: "What this pillar covers, what it delivers, and why it matters in 2-3 lines.", tags: ["TAG", "TAG", "TAG"] },
      { num: "02", title: "PILLAR TWO",   body: "What this pillar covers, what it delivers, and why it matters in 2-3 lines.", tags: ["TAG", "TAG", "TAG"] },
      { num: "03", title: "PILLAR THREE", body: "What this pillar covers, what it delivers, and why it matters in 2-3 lines.", tags: ["TAG", "TAG", "TAG"] },
    ];
    pillars.forEach((p, i) => {
      const x = 0.5 + i * 4.27, y = 2.2, w = 4.07, h = 4.6;
      card(s, x, y, w, h, { accentBar: false });
      s.addShape("rect", { x, y, w: 0.04, h: 0.6, fill: { color: C.accent }, line: { type: "none" } });
      s.addText(p.num, { x: x + 0.3, y: y + 0.25, w: 1.5, h: 0.3, fontFace: F.mono, fontSize: 11, color: C.accent, bold: true });
      s.addText(p.title, { x: x + 0.3, y: y + 0.65, w: 3.7, h: 0.5, fontFace: F.display, fontSize: 22, bold: true, color: C.text });
      s.addText(p.body, { x: x + 0.3, y: y + 1.4, w: 3.5, h: 1.8, fontFace: F.body, fontSize: 12, color: C.text2 });
      p.tags.forEach((t, j) => {
        const tx = x + 0.3 + j * 1.15;
        s.addShape("rect", { x: tx, y: y + 3.95, w: 1.05, h: 0.3, fill: { color: C.bg }, line: { color: C.borderHi, width: 0.5 } });
        s.addText(t, { x: tx, y: y + 3.95, w: 1.05, h: 0.3, fontFace: F.mono, fontSize: 8, color: C.text2, align: "center", valign: "middle" });
      });
    });
  }],

  ["Tell", "2x2 quadrant", "quad_2x2", (s) => {
    header(s, "// 00  /  Matrix", "2 × 2 matrix.");
    const cells = [
      { x: 0.5, y: 2.2, label: "TOP-LEFT" },
      { x: 6.85, y: 2.2, label: "TOP-RIGHT" },
      { x: 0.5, y: 4.55, label: "BOTTOM-LEFT" },
      { x: 6.85, y: 4.55, label: "BOTTOM-RIGHT" },
    ];
    cells.forEach((c, i) => {
      card(s, c.x, c.y, 5.97, 2.2);
      if (i === 0) s.addShape("rect", { x: c.x, y: c.y, w: 5.97, h: 0.04, fill: { color: C.accent }, line: { type: "none" } });
      s.addText(c.label, { x: c.x + 0.3, y: c.y + 0.25, w: 5, h: 0.3, fontFace: F.mono, fontSize: 10, color: C.accent, bold: true });
      s.addText("Quadrant title", { x: c.x + 0.3, y: c.y + 0.6, w: 5, h: 0.5, fontFace: F.display, fontSize: 18, bold: true, color: C.text });
      s.addText("Short description that fits in two lines maximum within the cell.",
        { x: c.x + 0.3, y: c.y + 1.15, w: 5.4, h: 0.9, fontFace: F.body, fontSize: 11, color: C.text2 });
    });
  }],

  ["Tell", "Image-led hero", "image_hero", (s) => {
    s.addShape("rect", { x: 0, y: 0, w: 13.333, h: 7.5, fill: { color: "0E1419" }, line: { type: "none" } });
    s.addText("[ REPLACE WITH FULL-BLEED HERO IMAGE ]", { x: 7.0, y: 0.45, w: 6.0, h: 0.3,
      fontFace: F.mono, fontSize: 8, color: "243140", align: "right", valign: "top" });
    s.addShape("rect", { x: 0, y: 0, w: 7.0, h: 7.5, fill: { color: C.bg, transparency: 10 }, line: { type: "none" } });
    eyebrow(s, 0.5, 0.5, "// 00  /  In the field");
    s.addText("First line of the headline.", { x: 0.5, y: 3.0, w: 6.5, h: 0.9, fontFace: F.display, fontSize: 36, bold: true, color: C.text });
    s.addText("Second line in accent.", { x: 0.5, y: 3.85, w: 6.5, h: 0.9, fontFace: F.display, fontSize: 36, bold: true, color: C.accent });
    s.addText("Optional caption, 1-2 lines.", { x: 0.5, y: 5.2, w: 6.5, h: 0.5, fontFace: F.body, fontSize: 14, color: C.text2 });
  }],

  ["Tell", "Quote", "quote", (s) => {
    eyebrow(s, 0.5, 0.5, "// In their words");
    s.addText("“", { x: 0.5, y: 1.3, w: 2, h: 2, fontFace: F.display, fontSize: 200, color: C.accent, bold: true, valign: "top" });
    s.addText("Replace with the quote text. Keep it under three lines so it doesn't shrink. Use real attribution underneath, not generic.",
      { x: 0.5, y: 3.0, w: 12.33, h: 2.4, fontFace: F.display, fontSize: 26, color: C.text, italic: true, lineSpacingMultiple: 1.15 });
    s.addShape("line", { x: 0.5, y: 5.8, w: 1.0, h: 0, line: { color: C.accent, width: 1.5 } });
    s.addText("Speaker name", { x: 0.5, y: 5.95, w: 6, h: 0.4, fontFace: F.body, fontSize: 14, bold: true, color: C.text });
    s.addText("Title  //  Organisation", { x: 0.5, y: 6.3, w: 6, h: 0.3, fontFace: F.mono, fontSize: 10, color: C.text2 });
  }],

  // ---------- SHOW ----------
  ["Show", "Stats grid (4 KPIs)", "stats_grid", (s) => {
    header(s, "// 00  /  Snapshot", "Snapshot title.");
    const stats = [
      ["00",   "LABEL ONE",   "supporting note one"],
      ["00",   "LABEL TWO",   "supporting note two"],
      ["00",   "LABEL THREE", "supporting note three"],
      ["00",   "LABEL FOUR",  "supporting note four"],
    ];
    stats.forEach((st, i) => {
      const x = 0.5 + (i % 2) * 6.35, y = 2.3 + Math.floor(i/2) * 2.3;
      bigNumberBlock(s, x, y, st[0], st[1], st[2]);
    });
  }],

  ["Show", "Single big number", "single_big_number", (s) => {
    header(s, "// 00  /  Headline metric", "Headline number.");
    s.addText("00.0%", { x: 0.5, y: 2.6, w: 12.33, h: 3.0,
      fontFace: F.display, fontSize: 240, bold: true, color: C.accent, align: "center" });
    s.addText("ONE-LINE LABEL THAT SAYS WHAT THIS NUMBER IS.", { x: 0.5, y: 5.6, w: 12.33, h: 0.4,
      fontFace: F.mono, fontSize: 13, color: C.text, bold: true, align: "center" });
    s.addText("Optional supporting line in body text.", { x: 0.5, y: 6.05, w: 12.33, h: 0.4,
      fontFace: F.body, fontSize: 13, color: C.text2, align: "center" });
  }],

  ["Show", "Comparison (X vs Y)", "comparison", (s) => {
    header(s, "// 00  /  Comparison", "X vs. Y.");
    const cols = [
      { tag: "OPTION A", title: "Option A", items: [["Attribute 1","value"],["Attribute 2","value"],["Attribute 3","value"],["Attribute 4","value"]], dim: true },
      { tag: "OPTION B", title: "Option B", items: [["Attribute 1","value"],["Attribute 2","value"],["Attribute 3","value"],["Attribute 4","value"]], dim: false },
    ];
    cols.forEach((c, i) => {
      const x = 0.5 + i * 6.35, y = 2.2;
      card(s, x, y, 5.97, 4.7, { borderColor: c.dim ? C.border : C.accent, borderWidth: c.dim ? 0.75 : 1.5 });
      s.addText(c.tag, { x: x + 0.3, y: y + 0.25, w: 4, h: 0.3, fontFace: F.mono, fontSize: 10,
        color: c.dim ? C.text3 : C.accent, bold: true });
      s.addText(c.title, { x: x + 0.3, y: y + 0.6, w: 5, h: 0.55, fontFace: F.display, fontSize: 24,
        bold: true, color: c.dim ? C.text2 : C.text });
      s.addShape("line", { x: x + 0.3, y: y + 1.4, w: 5.4, h: 0, line: { color: C.border, width: 0.5 } });
      c.items.forEach((it, j) => {
        const ry = y + 1.6 + j * 0.7;
        s.addText(it[0], { x: x + 0.3, y: ry, w: 2.5, h: 0.4, fontFace: F.mono, fontSize: 10, color: C.text3 });
        s.addText(it[1], { x: x + 2.6, y: ry, w: 3.2, h: 0.4, fontFace: F.body, fontSize: 13, bold: !c.dim,
          color: c.dim ? C.text2 : C.text, align: "right" });
      });
    });
  }],

  ["Show", "Before / after", "before_after", (s) => {
    header(s, "// 00  /  Before & after", "From X to Y.");
    [["BEFORE", 0.5, true], ["AFTER", 6.85, false]].forEach(([tag, x, dim]) => {
      card(s, x, 2.2, 5.97, 4.7, { borderColor: dim ? C.border : C.accent, borderWidth: dim ? 0.75 : 1.5 });
      s.addText(tag, { x: x + 0.3, y: 2.45, w: 4, h: 0.3, fontFace: F.mono, fontSize: 10,
        color: dim ? C.text3 : C.accent, bold: true });
      s.addText(dim ? "What was true." : "What is true now.", { x: x + 0.3, y: 2.8, w: 5.5, h: 0.55,
        fontFace: F.display, fontSize: 22, bold: true, color: dim ? C.text2 : C.text });
      placeholder(s, x + 0.3, 3.6, 5.4, 3.0, dim ? "[ BEFORE STATE ]" : "[ AFTER STATE ]");
    });
  }],

  ["Show", "Spec sheet", "spec_sheet", (s) => {
    header(s, "// 00  /  Specifications", "Product spec sheet.");
    placeholder(s, 0.5, 2.2, 5.0, 4.7, "[ TECHNICAL DRAWING ]");
    const specs = [
      ["SPEC ONE",  "value"], ["SPEC TWO",  "value"], ["SPEC THREE","value"],
      ["SPEC FOUR", "value"], ["SPEC FIVE", "value"], ["SPEC SIX",  "value"],
      ["SPEC SEVEN","value"], ["SPEC EIGHT","value"], ["SPEC NINE", "value"],
    ];
    specs.forEach((sp, i) => {
      const y = 2.2 + i * 0.5;
      s.addText(sp[0], { x: 5.8, y, w: 2.7, h: 0.4, fontFace: F.mono, fontSize: 10, color: C.text3, valign: "middle" });
      s.addText(sp[1], { x: 8.5, y, w: 4.3, h: 0.4, fontFace: F.body, fontSize: 13, color: C.text, valign: "middle", bold: true });
      if (i < specs.length - 1)
        s.addShape("line", { x: 5.8, y: y + 0.46, w: 7.0, h: 0, line: { color: C.border, width: 0.4 } });
    });
  }],

  ["Show", "Customer logos", "customer_logos", (s) => {
    header(s, "// 00  /  Customers", "Trusted by.");
    const cells = [];
    for (let r = 0; r < 2; r++) for (let cIdx = 0; cIdx < 4; cIdx++) cells.push([cIdx, r]);
    cells.forEach(([cIdx, r]) => {
      const x = 0.5 + cIdx * 3.13, y = 2.4 + r * 2.3, w = 2.93, h = 1.9;
      card(s, x, y, w, h);
      s.addText("[ LOGO ]", { x, y, w, h, fontFace: F.mono, fontSize: 11, color: C.text3, align: "center", valign: "middle" });
    });
  }],

  // ---------- PLAN ----------
  ["Plan", "Roadmap (quarters)", "roadmap", (s) => {
    header(s, "// 00  /  Roadmap", "18-month plan.");
    s.addShape("line", { x: 0.5, y: 4.3, w: 12.33, h: 0, line: { color: C.borderHi, width: 1 } });
    const milestones = [
      { q: "Q1", title: "Milestone 1", body: "What ships" },
      { q: "Q2", title: "Milestone 2", body: "What ships" },
      { q: "Q3", title: "Milestone 3", body: "What ships" },
      { q: "Q4", title: "Milestone 4", body: "What ships" },
      { q: "Q1+1", title: "Milestone 5", body: "What ships" },
    ];
    milestones.forEach((m, i) => {
      const x = 0.5 + i * 2.55 + 0.4;
      s.addShape("ellipse", { x: x - 0.12, y: 4.18, w: 0.24, h: 0.24, fill: { color: C.accent }, line: { type: "none" } });
      s.addShape("ellipse", { x: x - 0.06, y: 4.24, w: 0.12, h: 0.12, fill: { color: C.bg }, line: { type: "none" } });
      s.addText(m.q, { x: x - 0.75, y: 3.7, w: 1.5, h: 0.3, fontFace: F.mono, fontSize: 10, color: C.accent, align: "center", bold: true });
      s.addText(m.title, { x: x - 1.1, y: 4.7, w: 2.2, h: 0.4, fontFace: F.body, fontSize: 13, bold: true, color: C.text, align: "center" });
      s.addText(m.body, { x: x - 1.1, y: 5.1, w: 2.2, h: 0.6, fontFace: F.body, fontSize: 10, color: C.text2, align: "center" });
    });
  }],

  ["Plan", "Process — five steps", "process_5", (s) => {
    header(s, "// 00  /  How it works", "Five steps. No fluff.");
    const steps = [
      { n: "01", t: "Step one",   b: "What happens here\nin 2 lines" },
      { n: "02", t: "Step two",   b: "What happens here\nin 2 lines" },
      { n: "03", t: "Step three", b: "What happens here\nin 2 lines" },
      { n: "04", t: "Step four",  b: "What happens here\nin 2 lines" },
      { n: "05", t: "Step five",  b: "What happens here\nin 2 lines" },
    ];
    steps.forEach((st, i) => {
      const x = 0.5 + i * 2.55, y = 2.6, w = 2.35;
      card(s, x, y, w, 3.6);
      s.addText(st.n, { x: x + 0.2, y: y + 0.2, w: 1.5, h: 0.3, fontFace: F.mono, fontSize: 11, color: C.accent, bold: true });
      s.addText(st.t, { x: x + 0.2, y: y + 0.65, w: w - 0.4, h: 0.6, fontFace: F.display, fontSize: 22, bold: true, color: C.text });
      s.addText(st.b, { x: x + 0.2, y: y + 1.6, w: w - 0.4, h: 1.8, fontFace: F.body, fontSize: 11, color: C.text2 });
      if (i < steps.length - 1) s.addShape("rightTriangle", { x: x + w + 0.08, y: y + 1.7, w: 0.18, h: 0.2,
        fill: { color: C.accent }, line: { type: "none" }, rotate: 90 });
    });
  }],

  ["Plan", "Phase gates", "phase_gates", (s) => {
    header(s, "// 00  /  Programme", "Phase gates.");
    const phases = [
      { n: "P0", t: "Concept",   d: "Ideation, market sizing, kill-criteria" },
      { n: "P1", t: "Design",    d: "Architecture, BoM, partner selection" },
      { n: "P2", t: "Develop",   d: "Build, integrate, lab-test" },
      { n: "P3", t: "Validate",  d: "Field trials, certifications" },
      { n: "P4", t: "Deploy",    d: "Production, support, scale" },
    ];
    phases.forEach((p, i) => {
      const x = 0.5 + i * 2.55, y = 2.6, w = 2.4;
      // chevron-style block
      s.addShape("rect", { x, y, w, h: 1.0, fill: { color: i === 2 ? C.accent : C.surface },
        line: { color: C.border, width: 0.75 } });
      s.addText(p.n, { x, y, w, h: 1.0, fontFace: F.mono, fontSize: 11, color: i === 2 ? C.bg : C.accent,
        bold: true, align: "center", valign: "top", paraSpaceBefore: 4 });
      s.addText(p.t, { x, y: y + 0.35, w, h: 0.5, fontFace: F.display, fontSize: 18, bold: true,
        color: i === 2 ? C.bg : C.text, align: "center" });
      s.addText(p.d, { x, y: y + 1.2, w, h: 1.4, fontFace: F.body, fontSize: 10, color: C.text2, align: "center" });
    });
    s.addText("CURRENT PHASE", { x: 5.6, y: 5.0, w: 2.4, h: 0.3, fontFace: F.mono, fontSize: 9, color: C.accent, bold: true, align: "center" });
  }],

  ["Plan", "Maturity model", "maturity_model", (s) => {
    header(s, "// 00  /  Maturity", "Capability maturity.");
    const levels = [
      { n: "L1", t: "Initial",     d: "Ad-hoc, undocumented" },
      { n: "L2", t: "Repeatable",  d: "Patterns established" },
      { n: "L3", t: "Defined",     d: "Standardised, measured" },
      { n: "L4", t: "Managed",     d: "Predictable, optimised" },
      { n: "L5", t: "Optimising",  d: "Continuous improvement" },
    ];
    levels.forEach((lv, i) => {
      const w = 2.35, h = 0.6 + i * 0.3, x = 0.5 + i * 2.55, y = 6.5 - h;
      s.addShape("rect", { x, y, w, h,
        fill: { color: i === 2 ? C.accent : C.surface },
        line: { color: C.border, width: 0.75 } });
      s.addText(lv.n, { x, y: y + 0.1, w, h: 0.3, fontFace: F.mono, fontSize: 10,
        color: i === 2 ? C.bg : C.accent, bold: true, align: "center" });
      s.addText(lv.t, { x, y: y + 0.4, w, h: 0.4, fontFace: F.display, fontSize: 16, bold: true,
        color: i === 2 ? C.bg : C.text, align: "center" });
      s.addText(lv.d, { x, y: 6.6, w, h: 0.4, fontFace: F.body, fontSize: 9, color: C.text2, align: "center" });
    });
    s.addText("WE ARE HERE", { x: 5.6, y: 2.4, w: 2.4, h: 0.3, fontFace: F.mono, fontSize: 9, color: C.accent, bold: true, align: "center" });
  }],

  ["Plan", "System architecture", "system_arch", (s) => {
    header(s, "// 00  /  System", "System architecture.");
    const tiers = [
      { y: 2.3, lbl: "INPUTS",  boxes: ["Source 1", "Source 2", "Source 3", "Source 4"] },
      { y: 4.0, lbl: "ENGINE",  boxes: ["Module 1", "Module 2", "Module 3", "Module 4"] },
      { y: 5.7, lbl: "OUTPUTS", boxes: ["Result 1", "Result 2", "Result 3", "Result 4"] },
    ];
    tiers.forEach(t => {
      s.addText(t.lbl, { x: 0.5, y: t.y + 0.2, w: 1.6, h: 0.4, fontFace: F.mono, fontSize: 10, color: C.accent, bold: true });
      t.boxes.forEach((b, i) => {
        const x = 2.3 + i * 2.65, isEngine = t.lbl === "ENGINE";
        s.addShape("rect", { x, y: t.y, w: 2.45, h: 1.0,
          fill: { color: isEngine ? C.surface2 : C.surface },
          line: { color: isEngine ? C.accent : C.border, width: isEngine ? 1 : 0.75 } });
        s.addText(b, { x, y: t.y, w: 2.45, h: 1.0, fontFace: F.body, fontSize: 12, color: C.text, align: "center", valign: "middle", bold: isEngine });
      });
    });
    for (let i = 0; i < 4; i++) {
      const cx = 2.3 + i * 2.65 + 1.225;
      s.addShape("line", { x: cx, y: 3.3, w: 0, h: 0.7, line: { color: C.borderHi, width: 0.75 } });
      s.addShape("line", { x: cx, y: 5.0, w: 0, h: 0.7, line: { color: C.borderHi, width: 0.75 } });
    }
  }],

  // ---------- PEOPLE ----------
  ["People", "Team grid (5)", "team_5", (s) => {
    header(s, "// 00  /  People", "The team.");
    for (let i = 0; i < 5; i++) {
      const x = 0.5 + i * 2.5, y = 2.4;
      s.addShape("ellipse", { x: x + 0.45, y, w: 1.5, h: 1.5, fill: { color: C.surface }, line: { color: C.border, width: 1 } });
      s.addText("[ PHOTO ]", { x: x + 0.45, y: y + 0.6, w: 1.5, h: 0.3, fontFace: F.mono, fontSize: 8, color: C.text3, align: "center" });
      s.addText("Name " + (i+1), { x, y: y + 1.7, w: 2.4, h: 0.35, fontFace: F.body, fontSize: 12, bold: true, color: C.text, align: "center" });
      s.addText("Role title", { x, y: y + 2.05, w: 2.4, h: 0.3, fontFace: F.mono, fontSize: 9, color: C.accent, align: "center" });
      s.addText("One-line bio", { x, y: y + 2.35, w: 2.4, h: 0.3, fontFace: F.body, fontSize: 10, color: C.text2, align: "center" });
    }
  }],

  ["People", "Single bio", "single_bio", (s) => {
    header(s, "// 00  /  Profile", "One member of the team.");
    s.addShape("ellipse", { x: 0.7, y: 2.3, w: 3.5, h: 3.5, fill: { color: C.surface }, line: { color: C.border, width: 1 } });
    s.addText("[ PHOTO ]", { x: 0.7, y: 3.85, w: 3.5, h: 0.4, fontFace: F.mono, fontSize: 10, color: C.text3, align: "center" });
    s.addText("Name", { x: 4.6, y: 2.3, w: 8, h: 0.7, fontFace: F.display, fontSize: 36, bold: true, color: C.text });
    s.addText("ROLE  //  ORGANISATION", { x: 4.6, y: 3.0, w: 8, h: 0.3, fontFace: F.mono, fontSize: 11, color: C.accent, bold: true });
    s.addText("Two- to four-line bio. Lead with the most credible thing. Past affiliations and named achievements outperform vague claims of years of experience.",
      { x: 4.6, y: 3.6, w: 8, h: 1.6, fontFace: F.body, fontSize: 14, color: C.text2 });
    const creds = [["FORMER", "Past role"], ["AWARD", "Notable recognition"], ["EXPERTISE", "Domain"]];
    creds.forEach((c, i) => {
      const y = 5.5 + i * 0.5;
      s.addText(c[0], { x: 4.6, y, w: 1.8, h: 0.3, fontFace: F.mono, fontSize: 10, color: C.text3 });
      s.addText(c[1], { x: 6.5, y, w: 6, h: 0.3, fontFace: F.body, fontSize: 12, color: C.text });
    });
  }],

  ["People", "Stakeholder map", "stakeholder_map", (s) => {
    header(s, "// 00  /  Stakeholders", "Who needs what.");
    const groups = [
      { title: "DECIDERS",   names: ["Stakeholder A", "Stakeholder B"] },
      { title: "INFLUENCERS",names: ["Stakeholder C", "Stakeholder D", "Stakeholder E"] },
      { title: "USERS",      names: ["Group F", "Group G"] },
      { title: "BLOCKERS",   names: ["Risk source H"] },
    ];
    groups.forEach((g, i) => {
      const x = 0.5 + (i % 2) * 6.35, y = 2.3 + Math.floor(i/2) * 2.4, w = 5.97, h = 2.2;
      card(s, x, y, w, h);
      s.addText(g.title, { x: x + 0.3, y: y + 0.25, w: 5, h: 0.3, fontFace: F.mono, fontSize: 10, color: C.accent, bold: true });
      g.names.forEach((n, j) => {
        const ny = y + 0.65 + j * 0.4;
        s.addText("• " + n, { x: x + 0.3, y: ny, w: 5.4, h: 0.35, fontFace: F.body, fontSize: 13, color: C.text });
      });
    });
  }],

  // ---------- MANAGE ----------
  ["Manage", "Project status (RAG)", "project_status", (s) => {
    header(s, "// 00  /  Q2 dashboard", "Programme status.");
    const kpis = [
      { k: "Schedule", v: "ON TRACK", d: "Q2 milestones met", up: true },
      { k: "Scope",    v: "AT RISK",  d: "Two changes pending", up: false },
      { k: "Budget",   v: "ON TRACK", d: "82% utilised", up: true },
      { k: "Quality",  v: "ON TRACK", d: "0 sev-1 open",  up: true },
    ];
    kpis.forEach((k, i) => {
      const x = 0.5 + i * 3.13, y = 2.2;
      kpiTile(s, x, y, 2.93, 1.5, k.v, k.k, k.d, k.up);
    });
    card(s, 0.5, 3.95, 12.33, 2.95);
    s.addText("HIGHLIGHTS  /  THIS PERIOD", { x: 0.7, y: 4.05, w: 7, h: 0.3, fontFace: F.mono, fontSize: 9, color: C.text3 });
    const items = [
      "First highlight — what shipped, who delivered, why it mattered.",
      "Second highlight — supplier or partner update of consequence.",
      "Third highlight — any external recognition or milestone passed.",
      "Fourth highlight — change in plan or scope worth flagging.",
    ];
    items.forEach((it, i) => {
      const y = 4.55 + i * 0.5;
      s.addText("•", { x: 0.7, y, w: 0.3, h: 0.4, fontFace: F.body, fontSize: 14, color: C.accent });
      s.addText(it, { x: 1.0, y, w: 11.0, h: 0.4, fontFace: F.body, fontSize: 12, color: C.text });
    });
  }],

  ["Manage", "Risks & mitigations", "risks", (s) => {
    header(s, "// 00  /  Risks", "Risks & mitigations.");
    s.addShape("line", { x: 0.5, y: 2.2, w: 12.33, h: 0, line: { color: C.borderHi, width: 1 } });
    const headers_ = [["RISK", 0.5, 4.5], ["IMPACT", 5.2, 1.2], ["LIKELIHOOD", 6.5, 1.5], ["MITIGATION", 8.2, 4.6]];
    headers_.forEach(h => s.addText(h[0], { x: h[1], y: 2.3, w: h[2], h: 0.3, fontFace: F.mono, fontSize: 9, color: C.text3, bold: true }));
    const rows = [
      { risk: "Risk description one", impact: "HIGH",   like: "MED",  mit: "Mitigation plan one in 1-2 lines.", color: C.alert },
      { risk: "Risk description two", impact: "MED",    like: "HIGH", mit: "Mitigation plan two in 1-2 lines.", color: C.warn },
      { risk: "Risk description three", impact: "LOW",  like: "MED",  mit: "Mitigation plan three in 1-2 lines.", color: C.ok },
      { risk: "Risk description four", impact: "MED",   like: "LOW",  mit: "Mitigation plan four in 1-2 lines.", color: C.warn },
    ];
    rows.forEach((r, i) => {
      const y = 2.85 + i * 0.95;
      s.addText(r.risk, { x: 0.5, y, w: 4.5, h: 0.7, fontFace: F.body, fontSize: 12, color: C.text, valign: "top" });
      s.addShape("ellipse", { x: 5.2, y: y + 0.1, w: 0.2, h: 0.2, fill: { color: r.color }, line: { type: "none" } });
      s.addText(r.impact, { x: 5.45, y, w: 0.95, h: 0.3, fontFace: F.mono, fontSize: 10, color: C.text, bold: true });
      s.addText(r.like, { x: 6.5, y, w: 1.5, h: 0.3, fontFace: F.mono, fontSize: 10, color: C.text, bold: true });
      s.addText(r.mit, { x: 8.2, y, w: 4.6, h: 0.7, fontFace: F.body, fontSize: 11, color: C.text2, valign: "top" });
      s.addShape("line", { x: 0.5, y: y + 0.85, w: 12.33, h: 0, line: { color: C.border, width: 0.4 } });
    });
  }],

  ["Manage", "Action items", "action_items", (s) => {
    header(s, "// 00  /  Actions", "Who's doing what.");
    s.addShape("line", { x: 0.5, y: 2.2, w: 12.33, h: 0, line: { color: C.borderHi, width: 1 } });
    const headers_ = [["ACTION", 0.5, 6.5], ["OWNER", 7.2, 2.2], ["DUE", 9.5, 1.5], ["STATUS", 11.1, 1.7]];
    headers_.forEach(h => s.addText(h[0], { x: h[1], y: 2.3, w: h[2], h: 0.3, fontFace: F.mono, fontSize: 9, color: C.text3, bold: true }));
    const rows = [
      { a: "Action item one — concrete, verb-first", o: "Owner A", due: "DD MMM", st: "OPEN",     color: C.warn },
      { a: "Action item two", o: "Owner B", due: "DD MMM", st: "IN PROG",  color: C.accent },
      { a: "Action item three", o: "Owner C", due: "DD MMM", st: "DONE",   color: C.ok },
      { a: "Action item four", o: "Owner A", due: "DD MMM", st: "BLOCKED", color: C.alert },
      { a: "Action item five", o: "Owner D", due: "DD MMM", st: "OPEN",    color: C.warn },
    ];
    rows.forEach((r, i) => {
      const y = 2.8 + i * 0.7;
      s.addText(r.a, { x: 0.5, y, w: 6.5, h: 0.5, fontFace: F.body, fontSize: 12, color: C.text, valign: "top" });
      s.addText(r.o, { x: 7.2, y, w: 2.2, h: 0.5, fontFace: F.body, fontSize: 12, color: C.text2, valign: "top" });
      s.addText(r.due, { x: 9.5, y, w: 1.5, h: 0.5, fontFace: F.mono, fontSize: 11, color: C.text2, valign: "top" });
      s.addShape("rect", { x: 11.1, y: y + 0.05, w: 1.5, h: 0.35,
        fill: { color: C.bg }, line: { color: r.color, width: 1 } });
      s.addText(r.st, { x: 11.1, y: y + 0.05, w: 1.5, h: 0.35, fontFace: F.mono, fontSize: 9, color: r.color,
        bold: true, align: "center", valign: "middle" });
      s.addShape("line", { x: 0.5, y: y + 0.6, w: 12.33, h: 0, line: { color: C.border, width: 0.4 } });
    });
  }],

  // ---------- CLOSE ----------
  ["Close", "Q & A", "qna", (s) => {
    s.addShape("rect", { x: 0.5, y: 3.2, w: 0.06, h: 1.2, fill: { color: C.accent }, line: { type: "none" } });
    s.addText("DISCUSSION", { x: 0.7, y: 3.2, w: 4, h: 0.3, fontFace: F.mono, fontSize: 11, color: C.accent, bold: true });
    s.addText("Questions?", { x: 0.7, y: 3.55, w: 12, h: 1.4,
      fontFace: F.display, fontSize: 80, bold: true, color: C.text });
  }],

  ["Close", "Next steps", "next_steps", (s) => {
    header(s, "// 00  /  Next", "What happens next.");
    const steps = [
      ["BY FRIDAY",   "Action one — owner — context"],
      ["NEXT WEEK",   "Action two — owner — context"],
      ["WITHIN MONTH","Action three — owner — context"],
      ["QUARTERLY",   "Cadence we'll keep going forward"],
    ];
    steps.forEach((st, i) => {
      const y = 2.4 + i * 0.95;
      s.addText(st[0], { x: 0.5, y, w: 2.4, h: 0.4, fontFace: F.mono, fontSize: 11, color: C.accent, bold: true });
      s.addText(st[1], { x: 3.0, y, w: 9.5, h: 0.5, fontFace: F.body, fontSize: 16, color: C.text });
      s.addShape("line", { x: 0.5, y: y + 0.7, w: 12.33, h: 0, line: { color: C.border, width: 0.5 } });
    });
  }],

  ["Close", "Contact", "contact", (s) => {
    header(s, "// 00  /  Get in touch", "Let's build.", { size: 56 });
    s.addText("If you are working on a hard problem, we want to hear about it.",
      { x: 0.5, y: 2.4, w: 9, h: 0.6, fontFace: F.body, fontSize: 16, color: C.text2 });
    const contacts = [
      ["WEB",   "thoughtrons.in"],
      ["EMAIL", "business@thoughtrons.in"],
      ["PHONE", "+91 8920 656 467"],
      ["BASE",  "IIT Ropar  /  Punjab, India"],
    ];
    contacts.forEach((c, i) => {
      const y = 4.0 + i * 0.65;
      s.addText(c[0], { x: 0.5, y, w: 1.5, h: 0.4, fontFace: F.mono, fontSize: 10, color: C.text3, valign: "middle" });
      s.addText(c[1], { x: 2.2, y, w: 7, h: 0.4, fontFace: F.body, fontSize: 16, color: C.text, valign: "middle" });
      s.addShape("line", { x: 0.5, y: y + 0.5, w: 8.5, h: 0, line: { color: C.border, width: 0.5 } });
    });
  }],

  ["Close", "Thank you", "closing", (s) => {
    s.addText("THINK. DIAGNOSE. DEPLOY.", {
      x: 0.5, y: 3.7, w: 12.33, h: 0.4, fontFace: F.mono, fontSize: 11, color: C.text2, align: "center", bold: true });
    s.addText("Thank you.", {
      x: 0.5, y: 4.6, w: 12.33, h: 1.2, fontFace: F.display, fontSize: 72, bold: true, color: C.text, align: "center" });
  }],

  // ---------- CLASSIFICATION (banners) ----------
  ["Classification", "UNCLASSIFIED banner", "classify_unclassified",  (s) => bannerSlide(s, "UNCLASSIFIED",  "4ADE80")],
  ["Classification", "INTERNAL banner",     "classify_internal",      (s) => bannerSlide(s, "INTERNAL",      "ED8B1F")],
  ["Classification", "RESTRICTED banner",   "classify_restricted",    (s) => bannerSlide(s, "RESTRICTED",    "EF4444")],
  ["Classification", "CONFIDENTIAL banner", "classify_confidential",  (s) => bannerSlide(s, "CONFIDENTIAL",  "EF4444")],
];

// ============================================================
// BUILD ALL + write a manifest of layouts (used by the taskpane)
// ============================================================
async function buildAll() {
  const manifest = []; // category, name, key
  for (const [cat, name, key, fn] of LAYOUTS) {
    const pptx = makePptx();
    const slide = pptx.addSlide({ masterName: "DARK_MASTER" });
    fn(slide);
    await pptx.writeFile({ fileName: `slides_src/${key}.pptx` });
    manifest.push({ category: cat, name, key });
    console.log("WROTE", key);
  }
  fs.writeFileSync("src/layouts.json", JSON.stringify(manifest, null, 2));
  console.log(`\n${manifest.length} layouts built. Wrote src/layouts.json.`);
}
buildAll();
