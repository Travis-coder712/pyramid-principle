/*
 * Generates "Pyramid-Principle-Toolkit.pptx" — a set of reusable, fill-in
 * slide templates implementing Barbara Minto's Pyramid Principle.
 * Output: ../downloads/Pyramid-Principle-Toolkit.pptx
 */
const pptxgen = require("pptxgenjs");
const path = require("path");

const OUT = path.join(__dirname, "..", "downloads", "Pyramid-Principle-Toolkit.pptx");

// ---- Palette: "Midnight Executive" (consulting / McKinsey lineage) ----
const NAVY   = "1E2761";
const NAVY2  = "2E3C72";
const ICE    = "CADCFC";
const ICELT  = "EEF3FC";
const WHITE  = "FFFFFF";
const GOLD   = "E0A526";
const GOLDLT = "F7E9C6";
const INK    = "1A2138";
const MUTED  = "6B748F";
const LINECL = "C2CCE6";

const HEAD = "Georgia";
const BODY = "Calibri";

const W = 13.333;
const H = 7.5;
const M = 0.7; // margin

const shadow = () => ({ type: "outer", color: "1E2761", blur: 7, offset: 3, angle: 135, opacity: 0.16 });

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.author = "Travis Hughes · Studio";
pres.title = "The Pyramid Principle — Toolkit";

// ---------- shared helpers ----------
function eyebrow(slide, text, color) {
  slide.addText(text.toUpperCase(), {
    x: M, y: 0.55, w: W - 2 * M, h: 0.32, margin: 0,
    fontFace: BODY, fontSize: 12, bold: true, color: color || GOLD,
    charSpacing: 3, align: "left",
  });
}
function title(slide, text, color) {
  slide.addText(text, {
    x: M, y: 0.85, w: W - 2 * M, h: 0.8, margin: 0,
    fontFace: HEAD, fontSize: 34, bold: true, color: color || NAVY, align: "left",
  });
}
function badge(slide, x, y, d, letter, fill, txtcolor) {
  slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { type: "none" } });
  slide.addText(letter, {
    x, y, w: d, h: d, margin: 0, align: "center", valign: "middle",
    fontFace: HEAD, fontSize: 18, bold: true, color: txtcolor || WHITE,
  });
}

// ============================================================
// SLIDE 1 — Cover / how to use
// ============================================================
(() => {
  const s = pres.addSlide();
  s.background = { color: NAVY };

  // motif: stacked pyramid on the right
  const cx = 10.6;
  const rows = [
    { w: 1.5, color: GOLD },
    { w: 3.0, color: ICE },
    { w: 4.5, color: NAVY2 },
  ];
  let py = 2.0;
  rows.forEach((r) => {
    s.addShape(pres.shapes.RECTANGLE, { x: cx - r.w / 2, y: py, w: r.w, h: 0.85, fill: { color: r.color }, line: { type: "none" } });
    py += 1.0;
  });

  s.addText("BASED ON BARBARA MINTO'S METHOD", {
    x: M, y: 1.7, w: 7.4, h: 0.32, margin: 0,
    fontFace: BODY, fontSize: 12.5, bold: true, color: GOLD, charSpacing: 3,
  });
  s.addText("The Pyramid Principle", {
    x: M, y: 2.05, w: 7.6, h: 1.0, margin: 0,
    fontFace: HEAD, fontSize: 46, bold: true, color: WHITE,
  });
  s.addText("A take-away toolkit for communicating so you're understood the first time.", {
    x: M, y: 3.1, w: 7.2, h: 0.7, margin: 0,
    fontFace: BODY, fontSize: 18, italic: true, color: ICE,
  });

  s.addText([
    { text: "How to use this deck\n", options: { bold: true, color: WHITE, fontSize: 14, breakLine: true } },
    { text: "Each slide is a reusable template. Duplicate the one you need, replace the [bracketed prompts] with your own content, and delete the rest. The structures do the persuading — you just fill them in.", options: { color: ICE, fontSize: 13 } },
  ], {
    x: M, y: 4.25, w: 7.0, h: 1.2, margin: 0, lineSpacingMultiple: 1.1, valign: "top",
  });

  s.addText("Studio · studio-learn · Pyramid Principle", {
    x: M, y: H - 0.7, w: 7, h: 0.3, margin: 0, fontFace: BODY, fontSize: 10.5, color: MUTED,
  });
})();

// ============================================================
// SLIDE 2 — SCQA storyline
// ============================================================
(() => {
  const s = pres.addSlide();
  s.background = { color: ICELT };
  eyebrow(s, "Template · The opening", GOLD);
  title(s, "SCQA storyline");
  s.addText("Hook the reader before your answer lands. Walk them from settled ground to the exact question your document answers.", {
    x: M, y: 1.62, w: W - 2 * M, h: 0.5, margin: 0, fontFace: BODY, fontSize: 14, color: MUTED,
  });

  const blocks = [
    { l: "S", name: "Situation", prompt: "[State the stable, agreed background — something the reader already accepts as true. No tension yet.]", fill: NAVY },
    { l: "C", name: "Complication", prompt: "[What changed, went wrong, or is now at risk? The tension that makes action necessary.]", fill: NAVY },
    { l: "Q", name: "Question", prompt: "[The question the complication naturally raises in the reader's mind. Usually: \"What should we do?\"]", fill: NAVY },
    { l: "A", name: "Answer", prompt: "[Your answer. This becomes the governing thought at the top of your pyramid.]", fill: GOLD },
  ];
  let y = 2.35;
  const bh = 1.02, gap = 0.18;
  blocks.forEach((b) => {
    const isAns = b.l === "A";
    s.addShape(pres.shapes.RECTANGLE, {
      x: M, y, w: W - 2 * M, h: bh,
      fill: { color: WHITE }, line: { color: isAns ? GOLD : LINECL, width: isAns ? 2 : 1 },
      shadow: shadow(),
    });
    s.addShape(pres.shapes.RECTANGLE, { x: M, y, w: 0.12, h: bh, fill: { color: b.fill }, line: { type: "none" } });
    badge(s, M + 0.42, y + bh / 2 - 0.32, 0.64, b.l, b.fill, isAns ? NAVY : WHITE);
    s.addText(b.name, {
      x: M + 1.3, y: y + 0.14, w: 3.0, h: 0.4, margin: 0,
      fontFace: HEAD, fontSize: 18, bold: true, color: isAns ? GOLD : NAVY,
    });
    s.addText(b.prompt, {
      x: M + 1.3, y: y + 0.52, w: W - 2 * M - 1.7, h: 0.42, margin: 0,
      fontFace: BODY, fontSize: 13, italic: true, color: MUTED,
    });
    y += bh + gap;
  });
})();

// ============================================================
// SLIDE 3 — Governing thought (BLUF)
// ============================================================
(() => {
  const s = pres.addSlide();
  s.background = { color: ICELT };
  eyebrow(s, "Template · The answer first", GOLD);
  title(s, "Bottom line, up front");
  s.addText("Lead with the answer. Then give the three reasons it's true — each a complete sentence, together MECE.", {
    x: M, y: 1.62, w: W - 2 * M, h: 0.5, margin: 0, fontFace: BODY, fontSize: 14, color: MUTED,
  });

  // governing thought box
  s.addShape(pres.shapes.RECTANGLE, { x: M, y: 2.35, w: W - 2 * M, h: 1.5, fill: { color: NAVY }, line: { type: "none" }, shadow: shadow() });
  s.addText("GOVERNING THOUGHT", { x: M + 0.4, y: 2.55, w: 6, h: 0.3, margin: 0, fontFace: BODY, fontSize: 11.5, bold: true, color: GOLD, charSpacing: 2 });
  s.addText("[Your single answer, stated as a full sentence. If the reader remembered only one line, this is it.]", {
    x: M + 0.4, y: 2.9, w: W - 2 * M - 0.8, h: 0.85, margin: 0, fontFace: HEAD, fontSize: 19, italic: true, color: WHITE, valign: "top",
  });

  // three key lines
  const colW = (W - 2 * M - 2 * 0.4) / 3;
  const labels = ["Key line 1", "Key line 2", "Key line 3"];
  labels.forEach((lab, i) => {
    const x = M + i * (colW + 0.4);
    const yk = 4.25;
    s.addShape(pres.shapes.RECTANGLE, { x, y: yk, w: colW, h: 2.1, fill: { color: WHITE }, line: { color: LINECL, width: 1 }, shadow: shadow() });
    s.addShape(pres.shapes.RECTANGLE, { x, y: yk, w: colW, h: 0.08, fill: { color: GOLD }, line: { type: "none" } });
    s.addText(lab.toUpperCase(), { x: x + 0.25, y: yk + 0.22, w: colW - 0.5, h: 0.3, margin: 0, fontFace: BODY, fontSize: 11.5, bold: true, color: NAVY, charSpacing: 2 });
    s.addText("[A complete sentence saying WHY the governing thought is true — not just a topic label.]", {
      x: x + 0.25, y: yk + 0.62, w: colW - 0.5, h: 1.3, margin: 0, fontFace: BODY, fontSize: 13, italic: true, color: MUTED, valign: "top",
    });
  });

  s.addText("Test: do the three lines overlap? (they shouldn't) — and do they together fully answer the question? (they should).", {
    x: M, y: H - 0.62, w: W - 2 * M, h: 0.35, margin: 0, fontFace: BODY, fontSize: 11.5, italic: true, color: MUTED,
  });
})();

// ============================================================
// SLIDE 4 — The pyramid (visual)
// ============================================================
(() => {
  const s = pres.addSlide();
  s.background = { color: ICELT };
  eyebrow(s, "Template · The whole structure", GOLD);
  title(s, "The pyramid");

  const midX = W / 2;
  // apex
  const apexW = 5.0, apexH = 0.95, apexY = 1.95;
  s.addShape(pres.shapes.RECTANGLE, { x: midX - apexW / 2, y: apexY, w: apexW, h: apexH, fill: { color: GOLD }, line: { type: "none" }, shadow: shadow() });
  s.addText("[Governing thought]", { x: midX - apexW / 2, y: apexY, w: apexW, h: apexH, margin: 0, align: "center", valign: "middle", fontFace: HEAD, fontSize: 16, bold: true, color: NAVY });

  // key lines
  const klW = 3.55, klH = 0.95, klY = 3.45, klGap = 0.35;
  const totalW = klW * 3 + klGap * 2;
  let kx = midX - totalW / 2;
  const klCenters = [];
  for (let i = 0; i < 3; i++) {
    s.addShape(pres.shapes.RECTANGLE, { x: kx, y: klY, w: klW, h: klH, fill: { color: NAVY }, line: { type: "none" }, shadow: shadow() });
    s.addText(`[Key line ${i + 1}]`, { x: kx, y: klY, w: klW, h: klH, margin: 0, align: "center", valign: "middle", fontFace: BODY, fontSize: 14, bold: true, color: WHITE });
    klCenters.push(kx + klW / 2);
    kx += klW + klGap;
  }
  // connector apex -> key lines
  klCenters.forEach((cxk) => {
    s.addShape(pres.shapes.LINE, { x: midX, y: apexY + apexH, w: cxk - midX, h: klY - (apexY + apexH), line: { color: LINECL, width: 1.5 } });
  });

  // supporting facts under each key line
  const sfH = 0.62, sfY = 5.05;
  klCenters.forEach((cxk) => {
    for (let j = 0; j < 2; j++) {
      const sy = sfY + j * (sfH + 0.18);
      const sw = klW - 0.2;
      const sx = cxk - sw / 2;
      s.addShape(pres.shapes.RECTANGLE, { x: sx, y: sy, w: sw, h: sfH, fill: { color: WHITE }, line: { color: LINECL, width: 1 } });
      s.addText("[Supporting fact or data]", { x: sx, y: sy, w: sw, h: sfH, margin: 0, align: "center", valign: "middle", fontFace: BODY, fontSize: 11, italic: true, color: MUTED });
    }
    s.addShape(pres.shapes.LINE, { x: cxk, y: klY + klH, w: 0, h: sfY - (klY + klH), line: { color: LINECL, width: 1.5 } });
  });

  // side annotations
  s.addText([
    { text: "Vertical: ", options: { bold: true, color: NAVY } },
    { text: "each box answers the question its parent raises.", options: { color: MUTED } },
  ], { x: M, y: H - 0.62, w: 6, h: 0.35, margin: 0, fontFace: BODY, fontSize: 11.5, italic: false });
  s.addText([
    { text: "Horizontal: ", options: { bold: true, color: NAVY } },
    { text: "boxes in a group are logically ordered and MECE.", options: { color: MUTED } },
  ], { x: W - M - 6, y: H - 0.62, w: 6, h: 0.35, margin: 0, align: "right", fontFace: BODY, fontSize: 11.5 });
})();

// ============================================================
// SLIDE 5 — MECE worksheet
// ============================================================
(() => {
  const s = pres.addSlide();
  s.background = { color: ICELT };
  eyebrow(s, "Worksheet · Group sanity-check", GOLD);
  title(s, "MECE check");
  s.addText("Before you commit a grouping, test it. Good groups have no overlaps and no gaps.", {
    x: M, y: 1.62, w: W - 2 * M, h: 0.4, margin: 0, fontFace: BODY, fontSize: 14, color: MUTED,
  });

  const colW = (W - 2 * M - 0.5) / 2;
  const defs = [
    { t: "Mutually Exclusive", s: "No two items overlap. Each fact belongs to exactly one group.", q: "Could any item sit in two groups? If yes, re-cut." },
    { t: "Collectively Exhaustive", s: "The groups together cover everything relevant. Nothing important is left out.", q: "What's missing? What would a sceptic say you ignored?" },
  ];
  defs.forEach((d, i) => {
    const x = M + i * (colW + 0.5);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 2.3, w: colW, h: 1.7, fill: { color: NAVY }, line: { type: "none" }, shadow: shadow() });
    s.addText(d.t, { x: x + 0.35, y: 2.5, w: colW - 0.7, h: 0.45, margin: 0, fontFace: HEAD, fontSize: 19, bold: true, color: GOLD });
    s.addText(d.s, { x: x + 0.35, y: 2.98, w: colW - 0.7, h: 0.6, margin: 0, fontFace: BODY, fontSize: 13, color: ICE, valign: "top" });
    s.addText(d.q, { x: x + 0.35, y: 3.55, w: colW - 0.7, h: 0.4, margin: 0, fontFace: BODY, fontSize: 12, italic: true, color: WHITE });
  });

  // worksheet rows
  s.addText("YOUR GROUPS", { x: M, y: 4.25, w: 6, h: 0.3, margin: 0, fontFace: BODY, fontSize: 11.5, bold: true, color: NAVY, charSpacing: 2 });
  let ry = 4.65;
  for (let i = 0; i < 4; i++) {
    s.addShape(pres.shapes.RECTANGLE, { x: M, y: ry, w: 0.34, h: 0.34, fill: { color: WHITE }, line: { color: NAVY, width: 1.5 } });
    s.addShape(pres.shapes.RECTANGLE, { x: M + 0.55, y: ry + 0.33, w: W - 2 * M - 0.55, h: 0.012, fill: { color: LINECL }, line: { type: "none" } });
    s.addText("[Group name — and the one idea that summarises everything in it]", {
      x: M + 0.55, y: ry - 0.02, w: W - 2 * M - 0.6, h: 0.34, margin: 0, fontFace: BODY, fontSize: 12.5, italic: true, color: MUTED, valign: "middle",
    });
    ry += 0.6;
  }
})();

// ============================================================
// SLIDE 6 — Deductive vs inductive reference
// ============================================================
(() => {
  const s = pres.addSlide();
  s.background = { color: NAVY };
  eyebrow(s, "Reference card · How a group hangs together", GOLD);
  s.addText("Two ways to order a group", { x: M, y: 0.85, w: W - 2 * M, h: 0.8, margin: 0, fontFace: HEAD, fontSize: 34, bold: true, color: WHITE });

  const colW = (W - 2 * M - 0.5) / 2;

  // Deductive
  let x = M;
  s.addShape(pres.shapes.RECTANGLE, { x, y: 2.05, w: colW, h: 3.7, fill: { color: NAVY2 }, line: { color: GOLD, width: 1.5 }, shadow: shadow() });
  s.addText("Deductive", { x: x + 0.4, y: 2.25, w: colW - 0.8, h: 0.5, margin: 0, fontFace: HEAD, fontSize: 22, bold: true, color: GOLD });
  s.addText("An argument in steps. Each line follows from the one before.", { x: x + 0.4, y: 2.78, w: colW - 0.8, h: 0.5, margin: 0, fontFace: BODY, fontSize: 13, color: ICE });
  s.addText([
    { text: "1.  A general statement is true.", options: { breakLine: true, paraSpaceAfter: 8 } },
    { text: "2.  A statement about a related point.", options: { breakLine: true, paraSpaceAfter: 8 } },
    { text: "3.  Therefore — what it implies.", options: {} },
  ], { x: x + 0.4, y: 3.45, w: colW - 0.8, h: 1.5, margin: 0, fontFace: BODY, fontSize: 14, color: WHITE });
  s.addText("Use sparingly — readers tire of following long chains.", { x: x + 0.4, y: 5.2, w: colW - 0.8, h: 0.4, margin: 0, fontFace: BODY, fontSize: 11.5, italic: true, color: ICE });

  // Inductive
  x = M + colW + 0.5;
  s.addShape(pres.shapes.RECTANGLE, { x, y: 2.05, w: colW, h: 3.7, fill: { color: NAVY2 }, line: { color: ICE, width: 1.5 }, shadow: shadow() });
  s.addText("Inductive", { x: x + 0.4, y: 2.25, w: colW - 0.8, h: 0.5, margin: 0, fontFace: HEAD, fontSize: 22, bold: true, color: ICE });
  s.addText("A group of like ideas, summarised by one. Usually clearer.", { x: x + 0.4, y: 2.78, w: colW - 0.8, h: 0.5, margin: 0, fontFace: BODY, fontSize: 13, color: ICE });
  s.addText([
    { text: "Reason one  ·  Reason two  ·  Reason three", options: { breakLine: true, paraSpaceAfter: 8, color: WHITE } },
    { text: "— all the same kind of thing —", options: { breakLine: true, paraSpaceAfter: 8, italic: true, color: ICE } },
    { text: "So what? → the one idea above them.", options: { color: GOLD, bold: true } },
  ], { x: x + 0.4, y: 3.45, w: colW - 0.8, h: 1.5, margin: 0, fontFace: BODY, fontSize: 14 });
  s.addText("Order by: time · structure · degree of importance.", { x: x + 0.4, y: 5.2, w: colW - 0.8, h: 0.4, margin: 0, fontFace: BODY, fontSize: 11.5, italic: true, color: ICE });

  s.addText("Rule of thumb: if the ideas are the same kind of thing, group them (inductive). If one leads to the next, step through them (deductive).", {
    x: M, y: 6.1, w: W - 2 * M, h: 0.7, margin: 0, fontFace: BODY, fontSize: 13, italic: true, color: GOLD, align: "center",
  });
})();

pres.writeFile({ fileName: OUT }).then(() => {
  console.log("Wrote", OUT);
});
