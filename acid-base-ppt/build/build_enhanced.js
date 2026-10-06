// Step 2: the enhanced "pH pastel" deck.
// Every original statement is kept; slides gain diagrams, everyday chemicals, a titration chart and speaker notes.
const fs = require("fs");
const path = require("path");
const React = require("react");
const RDS = require("react-dom/server");
const sharp = require("sharp");
const pptxgen = require("pptxgenjs");
const { P } = require("./palette");
const { postprocess } = require("./postprocess");

const OUT = process.argv[2] || path.join(__dirname, "out", "Acid_Base_Concepts_Enhanced.pptx");
fs.mkdirSync(path.dirname(OUT), { recursive: true });
const A = (f) => path.join(__dirname, "assets", f);
const ICONSETS = { lu: require("react-icons/lu"), gi: require("react-icons/gi"), fa6: require("react-icons/fa6") };

const THEME = {
  name: "pH Pastel",
  colors: { dk1: P.ink, lt1: P.white, dk2: P.inkSoft, lt2: P.bg, accent1: P.rose, accent2: P.peach, accent3: P.butter,
    accent4: P.mint, accent5: P.sky, accent6: P.lav, hlink: P.skyD, folHlink: P.lavD },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5 in
pres.title = "Acid–Base Concepts";
pres.subject = "F.Y. B.Sc. – Semester II | Inorganic Chemistry";
pres.author = "Acid–Base Concepts presentation team";
pres.theme = { headFontFace: "Calibri", bodyFontFace: "Calibri" };
const SH = pres.shapes;
const C = pres.SchemeColor;
// scheme colours (follow the theme); tints and deep shades stay hex
const K = { ink: C.text1, inkSoft: C.text2, white: C.background1,
  rose: C.accent1, peach: C.accent2, butter: C.accent3, mint: C.accent4, sky: C.accent5, lav: C.accent6 };
const SPK = [K.rose, K.peach, K.butter, K.mint, K.sky, K.lav];

// ---------------------------------------------------------------- helpers
const iconCache = {};
async function icon(spec, hex, px = 256) {
  const key = spec + hex;
  if (!iconCache[key]) {
    const [set, name] = spec.split(":");
    const Comp = ICONSETS[set][name];
    if (!Comp) throw new Error("missing icon " + spec);
    let svg = RDS.renderToStaticMarkup(React.createElement(Comp, { size: px, color: "#" + hex })).replace(/currentColor/g, "#" + hex);
    if (!svg.includes("xmlns=")) svg = svg.replace("<svg", '<svg xmlns="http://www.w3.org/2000/svg"');
    const buf = await sharp(Buffer.from(svg)).resize(px, px).png().toBuffer();
    iconCache[key] = "image/png;base64," + buf.toString("base64");
  }
  return iconCache[key];
}

const softShadow = () => ({ type: "outer", color: P.shadow, opacity: 0.18, blur: 10, offset: 3, angle: 90 });

// {a:..} acid colour, {b:..} base, {m:..} mint, {l:..} lavender, {p:..} peach, {y:..} butter, {k:..} bold, {i:..} italic
const MARK = { a: P.roseD, b: P.skyD, m: P.mintD, l: P.lavD, p: P.peachD, y: P.butterD, q: P.aquaD };
function rich(str, base = {}) {
  const runs = [];
  const add = (t, o) => t.split(/(⇌)/).forEach((part) => {
    if (part) runs.push({ text: part, options: part === "⇌" ? { ...o, fontFace: "Cambria Math" } : { ...o } });
  });
  const re = /\{([abmlpyqki]):([^}]*)\}/g;
  let last = 0, m;
  while ((m = re.exec(str))) {
    if (m.index > last) add(str.slice(last, m.index), base);
    const o = { ...base };
    if (MARK[m[1]]) { o.color = MARK[m[1]]; o.bold = true; } else if (m[1] === "k") o.bold = true; else o.italic = true;
    add(m[2], o);
    last = re.lastIndex;
  }
  if (last < str.length) add(str.slice(last), base);
  return runs;
}
// several paragraphs -> one run list (breakLine on each paragraph's last run)
function paras(list, base = {}) {
  const out = [];
  list.forEach((p, i) => {
    const runs = typeof p === "string" ? rich(p, base) : p;
    runs.forEach((r, j) => out.push({ text: r.text, options: { ...r.options, ...(j === runs.length - 1 && i < list.length - 1 ? { breakLine: true } : {}) } }));
  });
  return out;
}
// K with a true subscript letter (there is no Unicode subscript "b")
const kSub = (letter, base = {}) => [{ text: "K", options: { ...base } }, { text: letter, options: { ...base, baseline: -500 } }];

function T(s, content, x, y, w, h, o = {}) {
  const runs = typeof content === "string" ? rich(content) : content;
  s.addText(runs, {
    x, y, w, h, isTextBox: true, margin: o.margin ?? 0, fontSize: o.size ?? 16, color: o.color ?? K.ink,
    bold: o.bold ?? false, italic: o.italic ?? false, align: o.align ?? "left", valign: o.valign ?? "top",
    charSpacing: o.cs, lineSpacingMultiple: o.ls, paraSpaceAfter: o.psa, objectName: o.name,
  });
}
function box(s, x, y, w, h, fill, o = {}) {
  s.addShape(o.shape ?? SH.ROUNDED_RECTANGLE, {
    x, y, w, h, rectRadius: o.r ?? 0.16,
    fill: { color: fill, transparency: o.transparency },
    line: o.line ? { color: o.line, width: o.lw ?? 1 } : { color: fill, width: 0.5, transparency: o.transparency },
    shadow: o.shadow ? softShadow() : undefined, objectName: o.name,
  });
}
const card = (s, x, y, w, h, fill = K.white, o = {}) =>
  box(s, x, y, w, h, fill, { shadow: true, line: fill === K.white ? "ECE7F6" : undefined, ...o });
async function dot(s, x, y, d, fill, spec, hex, k = 0.54) {
  s.addShape(SH.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { color: fill, width: 0.5 } });
  const z = d * k;
  s.addImage({ data: await icon(spec, hex), x: x + (d - z) / 2, y: y + (d - z) / 2, w: z, h: z });
}
function chip(s, txt, x, y, w, h, fill, o = {}) {
  box(s, x, y, w, h, fill, { r: o.r ?? h / 2, line: o.line, lw: o.lw, shadow: o.shadow });
  T(s, txt, x, y, w, h, { size: o.size ?? 14, bold: o.bold ?? true, color: o.color ?? K.ink, align: o.align ?? "center", valign: "middle", margin: o.margin ?? 0.04 });
}
const circleNum = (s, n, x, y, d, fill, col, size = 14) => {
  s.addShape(SH.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { color: fill, width: 0.5 } });
  T(s, String(n), x, y, d, d, { size, bold: true, color: col, align: "center", valign: "middle" });
};
const line = (s, x, y, w, h, color, width = 1.5, o = {}) =>
  s.addShape(SH.LINE, { x, y, w, h, line: { color, width, dashType: o.dash, endArrowType: o.end, beginArrowType: o.begin } });

// ---------------------------------------------------------------- layouts
pres.defineSlideMaster({
  title: "TITLE",
  background: { path: A("bg_title.jpg") },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 1.85, w: 6.6, h: 2.3, fontSize: 64, bold: true,
      color: P.ink, align: "left", valign: "middle", margin: 0, lineSpacingMultiple: 0.95 }, text: "" } },
    { placeholder: { options: { name: "subtitle", type: "body", x: 0.8, y: 4.22, w: 6.6, h: 0.55, fontSize: 24,
      color: P.inkSoft, align: "left", valign: "middle", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: P.bg },
  objects: [
    { image: { x: 13.333 - 2.9, y: 0, w: 2.9, h: 2.175, path: A("corner.png") } },
    { text: { text: "Acid–Base Concepts", options: { x: 8.6, y: 6.86, w: 3.45, h: 0.34, fontSize: 11, color: P.muted, align: "right", valign: "middle", margin: 0 } } },
    { placeholder: { options: { name: "eyebrow", type: "body", x: 0.6, y: 0.36, w: 9.8, h: 0.3, fontSize: 12, bold: true,
      charSpacing: 2, color: P.muted, align: "left", valign: "middle", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.64, w: 10.3, h: 0.8, fontSize: 36, bold: true,
      color: P.ink, align: "left", valign: "middle", margin: 0 }, text: "" } },
  ],
  slideNumber: { x: 12.2, y: 6.86, w: 0.53, h: 0.34, fontSize: 11, color: P.muted, align: "right" },
});
pres.defineSlideMaster({
  title: "CLOSING",
  background: { path: A("bg_close.jpg") },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 1.75, w: 6.9, h: 1.5, fontSize: 72, bold: true,
      color: P.ink, align: "left", valign: "middle", margin: 0 }, text: "" } },
  ],
});

let currentSection = null;
function section(title) { pres.addSection({ title }); currentSection = title; }

async function speakerChip(s, n) {
  box(s, 0.6, 6.84, 1.5, 0.38, SPK[n - 1], { r: 0.19, name: "Speaker chip" });
  s.addImage({ data: await icon("lu:LuMic", P.speaker[n - 1].deep), x: 0.73, y: 6.92, w: 0.22, h: 0.22 });
  T(s, `Speaker ${n}`, 0.99, 6.84, 1.05, 0.38, { size: 12, bold: true, valign: "middle", name: "Speaker name" });
  // where we are on the "pH walk": six dots, current one ringed
  for (let i = 0; i < 6; i++) {
    const cur = i === n - 1, d = cur ? 0.22 : 0.14, cx = 2.43 + i * 0.27, cy = 7.03;
    s.addShape(SH.OVAL, { x: cx - d / 2, y: cy - d / 2, w: d, h: d, fill: { color: SPK[i] },
      line: { color: cur ? P.ink : P.speaker[i].deep, width: cur ? 1.25 : 0.5 } });
  }
}
// eyebrow: [label, colour, rest]
async function slide(speaker, eyebrow, title, notes) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: currentSection });
  const [lab, col, rest] = eyebrow;
  const runs = [{ text: lab, options: col ? { color: col } : {} }];
  if (rest) runs.push({ text: "  ·  " + rest, options: {} });
  s.addText(runs, { placeholder: "eyebrow" });
  s.addText(title, { placeholder: "title" });
  await speakerChip(s, speaker);
  s.addNotes(notes);
  return s;
}

// ---------------------------------------------------------------- titration data (10 mL 0.1 M HCl vs 0.1 M NaOH)
function titrationPH(v) {
  if (Math.abs(v - 10) < 1e-9) return 7;
  if (v < 10) return -Math.log10((0.1 * (10 - v)) / (10 + v));
  return 14 + Math.log10((0.1 * (v - 10)) / (10 + v));
}

async function build() {
  // ================================================================ 1. TITLE
  section("Opening");
  {
    const s = pres.addSlide({ masterName: "TITLE", sectionTitle: currentSection });
    box(s, 0.8, 1.22, 5.3, 0.46, K.white, { r: 0.23, transparency: 10 });
    T(s, "F.Y. B.Sc.  ·  SEMESTER II  ·  INORGANIC CHEMISTRY", 0.8, 1.22, 5.3, 0.46, { size: 13, bold: true, color: K.inkSoft, cs: 1.5, align: "center", valign: "middle" });
    s.addText([{ text: "Acid", options: { color: P.roseD } }, { text: "–", options: { color: P.ink } },
      { text: "Base", options: { color: P.skyD, breakLine: true } }, { text: "Concepts", options: { color: P.ink } }], { placeholder: "title" });
    s.addText("A simple and understandable presentation", { placeholder: "subtitle" });
    box(s, 0.8, 5.0, 3.2, 0.62, K.white, { r: 0.31, shadow: true });
    T(s, "H⁺ + OH⁻ → H₂O", 0.8, 5.0, 3.2, 0.62, { size: 22, bold: true, align: "center", valign: "middle" });
    T(s, "the reaction at the heart of it all", 4.2, 5.0, 3.0, 0.62, { size: 14, italic: true, color: P.muted, valign: "middle" });
    T(s, "PRESENTED BY", 0.8, 5.98, 3, 0.28, { size: 11, bold: true, color: P.muted, cs: 2 });
    for (let i = 0; i < 6; i++) chip(s, `Speaker ${i + 1}`, 0.8 + i * 1.22, 6.32, 1.12, 0.4, SPK[i], { size: 12 });
    s.addImage({ path: A("hero.png"), x: 7.35, y: 0.95, w: 5.6, h: 5.133, altText: "Pastel test tubes in universal-indicator colours with a flask and a beaker" });
    s.addNotes("Speaker 1 opens. Good morning everyone! Today our group of six presents Acid–Base Concepts (F.Y. B.Sc. Semester II, Inorganic Chemistry). " +
      "A small detail to enjoy: each speaker has a colour taken from the pH scale, so as we go from Speaker 1 to Speaker 6 we walk from acidic pink to basic lavender.");
  }

  // ================================================================ SPEAKER 1
  section("Speaker 1");
  // 2. What are acids and bases?
  {
    const s = await slide(1, ["INTRODUCTION"], "What are Acids and Bases?",
      "Acid–base concepts help us understand how substances behave in chemical reactions. In simple words, an acid can give H⁺, " +
      "while a base can accept H⁺ or provide OH⁻, depending on the concept. We will study four main ideas: Arrhenius, Brønsted–Lowry, " +
      "Solvent System and Lewis. Like these steps, each concept is broader than the one before it.");
    T(s, "Acid–base concepts help us understand how substances behave in chemical reactions.", 0.6, 1.6, 12.13, 0.45, { size: 20, color: K.inkSoft });
    const y = 2.2, h = 1.85;
    card(s, 0.6, y, 5.92, h, P.roseT);
    await dot(s, 0.92, y + 0.37, 1.1, K.rose, "lu:LuFlaskConical", P.roseD);
    T(s, "ACID", 2.3, y + 0.25, 3.9, 0.42, { size: 22, bold: true, color: P.roseD, cs: 2 });
    T(s, paras(["In simple words,", "an acid can {k:give H⁺}."]), 2.3, y + 0.7, 3.95, 0.75, { size: 20 });
    card(s, 6.81, y, 5.92, h, P.skyT);
    await dot(s, 7.13, y + 0.37, 1.1, K.sky, "lu:LuBeaker", P.skyD);
    T(s, "BASE", 8.51, y + 0.25, 3.9, 0.42, { size: 22, bold: true, color: P.skyD, cs: 2 });
    T(s, paras(["A base can {k:accept H⁺}", "or {k:provide OH⁻}…"]), 8.51, y + 0.7, 3.95, 0.75, { size: 20 });
    T(s, "…depending on the concept", 8.51, y + 1.42, 3.95, 0.32, { size: 14, italic: true, color: K.inkSoft });

    T(s, "We will study four main ideas", 0.6, 4.3, 5.5, 0.4, { size: 18, bold: true });
    T(s, "{i:These concepts become broader as we move from one theory to another}  →", 5.6, 4.3, 7.13, 0.4, { size: 15, color: K.inkSoft, align: "right" });
    const steps = [["Arrhenius", "H⁺ and OH⁻ in water", K.rose, P.roseD, "lu:LuDroplets"], ["Brønsted–Lowry", "proton (H⁺) transfer", K.peach, P.peachD, "lu:LuArrowLeftRight"],
      ["Solvent System", "the solvent's own ions", K.mint, P.mintD, "lu:LuWaves"], ["Lewis", "electron pairs", K.sky, P.skyD, "lu:LuAtom"]];
    const sw = 2.83, hs = [1.0, 1.25, 1.5, 1.75];
    for (let i = 0; i < 4; i++) {
      const [name, sub, fill, deep, ic] = steps[i];
      const x = 0.6 + i * (sw + 0.27), hh = hs[i], yy = 6.5 - hh;
      box(s, x, yy, sw, hh, fill, { r: 0.14, name: `Step ${i + 1}` });
      circleNum(s, i + 1, x + 0.18, yy + 0.17, 0.4, K.white, deep);
      T(s, name, x + 0.68, yy + 0.14, sw - 0.8, 0.46, { size: 17, bold: true, valign: "middle" });
      T(s, sub, x + 0.2, yy + 0.66, sw - 0.4, 0.3, { size: 13, color: K.inkSoft });
      await dot(s, x + sw - 0.62, yy + hh - 0.6, 0.44, K.white, ic, deep, 0.6);
    }
  }

  // 3. pH scale (bonus)
  {
    const s = await slide(1, ["THE pH SCALE"], "Acids and Bases Around Us",
      "Before the theory, a quick look at acids and bases in daily life. The pH scale runs from 0 to 14: below 7 is acidic, 7 is neutral " +
      "and above 7 is basic. Battery acid, lemon juice and vinegar are acidic; pure water is neutral; baking soda, soap, ammonia, bleach and drain cleaner are basic. " +
      "(Values are approximate everyday pH values.) This slide is a bonus and can be skipped if time is short.");
    T(s, "pH tells us how acidic or basic a solution is: {a:below 7 is acidic}, {m:7 is neutral}, {b:above 7 is basic}.", 0.6, 1.6, 12.13, 0.42, { size: 18, color: K.inkSoft });
    const segW = 0.76, gap = 0.04, x0 = (13.333 - (15 * segW + 14 * gap)) / 2, barY = 3.5, barH = 0.62;
    for (let i = 0; i <= 14; i++) {
      const x = x0 + i * (segW + gap);
      box(s, x, barY, segW, barH, P.ph[i], { r: 0.12, name: `pH ${i}` });
      T(s, String(i), x, barY, segW, barH, { size: 18, bold: true, align: "center", valign: "middle" });
    }
    const cxOf = (ph) => x0 + ph * (segW + gap) + segW / 2;
    const deepOf = (ph) => (ph < 7 ? P.roseD : ph === 7 ? P.mintD : ph <= 10 ? P.skyD : P.lavD);
    const items = [[0, "Battery acid", "H₂SO₄", "gi:GiCarBattery", true], [2, "Lemon juice", "citric acid", "gi:GiLemon", false],
      [3, "Vinegar", "CH₃COOH", "fa6:FaBottleDroplet", true], [5, "Black coffee", "mildly acidic", "fa6:FaMugHot", false],
      [7, "Pure water", "H₂O", "fa6:FaDroplet", true], [8, "Baking soda", "NaHCO₃", "gi:GiPowder", false],
      [10, "Soap solution", "mildly basic", "gi:GiSoap", false], [11, "Ammonia solution", "NH₃ (aq)", "fa6:FaSprayCanSparkles", true],
      [13, "Bleach", "NaOCl", "fa6:FaJugDetergent", false], [14, "Drain cleaner", "NaOH", "fa6:FaSink", true]];
    for (const [ph, name, sub, ic, up] of items) {
      const cx = cxOf(ph), d = 0.62, lw = 1.9;
      const iy = up ? 2.06 : 4.42, ny = up ? 2.7 : 5.06;
      await dot(s, cx - d / 2, iy, d, P.ph[ph], ic, deepOf(ph), 0.56);
      T(s, name, cx - lw / 2, ny, lw, 0.27, { size: 13, bold: true, align: "center" });
      T(s, sub, cx - lw / 2, ny + 0.26, lw, 0.25, { size: 12, color: K.inkSoft, align: "center" });
      if (up) line(s, cx, 3.24, 0, 0.26, "B9B2D6", 1.25); else line(s, cx, 4.12, 0, 0.3, "B9B2D6", 1.25);
    }
    T(s, "NEUTRAL", cxOf(7) - 0.7, 4.18, 1.4, 0.28, { size: 11, bold: true, color: P.mintD, cs: 2, align: "center" });
    const zw = 7 * (segW + gap) - gap;
    box(s, x0, 5.9, zw, 0.46, P.roseT, { r: 0.23 });
    T(s, "←  More acidic  ·  more H⁺ ions", x0 + 0.25, 5.9, zw - 0.5, 0.46, { size: 14, bold: true, color: P.roseD, valign: "middle" });
    box(s, x0 + 8 * (segW + gap), 5.9, zw, 0.46, P.skyT, { r: 0.23 });
    T(s, "more OH⁻ ions  ·  More basic  →", x0 + 8 * (segW + gap) + 0.25, 5.9, zw - 0.5, 0.46, { size: 14, bold: true, color: P.skyD, valign: "middle", align: "right" });
  }

  // 4. Arrhenius basic idea
  {
    const s = await slide(1, ["CONCEPT 1", P.roseD, "ARRHENIUS (1884)"], "Arrhenius Concept – Basic Idea",
      "According to Arrhenius, an acid produces H⁺ ions when dissolved in water: HA → H⁺ + A⁻. A base produces OH⁻ ions when dissolved in water: " +
      "BOH → B⁺ + OH⁻. In water, the H⁺ ion attaches to a water molecule, so H⁺ is also represented as H₃O⁺, the hydronium ion.");
    T(s, "According to Arrhenius:", 0.6, 1.6, 7.45, 0.42, { size: 20, color: K.inkSoft });
    const rows = [[2.12, P.roseT, K.rose, P.roseD, "lu:LuFlaskConical", ["An {a:acid} produces {a:H⁺ ions}", "when dissolved in water."], "ACID", [["HA → ", null], ["H⁺", P.roseD], [" + A⁻", null]]],
      [4.27, P.skyT, K.sky, P.skyD, "lu:LuBeaker", ["A {b:base} produces {b:OH⁻ ions}", "when dissolved in water."], "BASE", [["BOH → B⁺ + ", null], ["OH⁻", P.skyD]]]];
    for (const [y, tint, fill, deep, ic, txt, tag, eq] of rows) {
      card(s, 0.6, y, 7.45, 1.95, tint);
      await dot(s, 0.92, y + 0.45, 1.05, fill, ic, deep);
      T(s, paras(txt), 2.25, y + 0.2, 5.55, 0.72, { size: 20, valign: "middle" });
      box(s, 2.25, y + 1.02, 5.5, 0.7, K.white, { r: 0.35 });
      chip(s, tag, 2.4, y + 1.14, 0.9, 0.46, fill, { size: 12, color: deep });
      T(s, eq.map(([t, c]) => ({ text: t, options: c ? { color: c } : {} })), 3.45, y + 1.02, 4.2, 0.7, { size: 26, bold: true, valign: "middle" });
    }
    card(s, 8.35, 2.12, 4.38, 4.1, P.lavT);
    T(s, "DID YOU KNOW?", 8.7, 2.32, 3.7, 0.3, { size: 12, bold: true, color: P.lavD, cs: 2 });
    s.addImage({ path: A("mol_h3o.png"), x: 9.46, y: 2.62, w: 2.16, h: 2.077, altText: "Hydronium ion H3O+: an oxygen atom bonded to three hydrogen atoms, with a positive charge" });
    T(s, "In water, H⁺ is also represented as {l:H₃O⁺} — the hydronium ion.", 8.7, 4.78, 3.7, 0.65, { size: 17 });
    box(s, 8.7, 5.5, 3.7, 0.55, K.white, { r: 0.275 });
    T(s, "H⁺ + H₂O → H₃O⁺", 8.7, 5.5, 3.7, 0.55, { size: 20, bold: true, align: "center", valign: "middle" });
  }

  // 5. Arrhenius examples
  {
    const s = await slide(1, ["CONCEPT 1", P.roseD, "ARRHENIUS"], "Arrhenius Acids and Bases – Examples",
      "Here are Arrhenius acids and bases we meet every day. Hydrochloric acid in our stomach, sulphuric acid in car batteries and acetic acid in vinegar give H⁺ in water. " +
      "Sodium hydroxide, potassium hydroxide and calcium hydroxide (slaked lime) give OH⁻. Acetic acid is drawn with an equilibrium arrow because it is a weak acid " +
      "and dissociates only partly; Speaker 2 explains this next.");
    chip(s, "ACIDS  →  give H⁺ in water", 0.6, 1.62, 3.4, 0.4, K.rose, { size: 13 });
    chip(s, "BASES  →  give OH⁻ in water", 0.6, 4.1, 3.4, 0.4, K.sky, { size: 13 });
    const ex = [
      ["gi:GiStomach", "Hydrochloric acid", "in our stomach (gastric juice)", "HCl → H⁺ + Cl⁻"],
      ["gi:GiCarBattery", "Sulphuric acid", "in car batteries", "H₂SO₄ → 2H⁺ + SO₄²⁻"],
      ["fa6:FaBottleDroplet", "Acetic acid", "in vinegar · a weak acid", "CH₃COOH ⇌ H⁺ + CH₃COO⁻"],
      ["gi:GiSoap", "Sodium hydroxide", "caustic soda · soap & drain cleaners", "NaOH → Na⁺ + OH⁻"],
      ["fa6:FaPumpSoap", "Potassium hydroxide", "caustic potash · liquid soaps", "KOH → K⁺ + OH⁻"],
      ["fa6:FaPaintRoller", "Calcium hydroxide", "slaked lime · limewater, whitewash", "Ca(OH)₂ → Ca²⁺ + 2OH⁻"]];
    for (let i = 0; i < 6; i++) {
      const [ic, name, where, eq] = ex[i], acid = i < 3;
      const x = 0.6 + (i % 3) * (3.84 + 0.305), y = acid ? 2.12 : 4.6;
      card(s, x, y, 3.84, 1.82);
      await dot(s, x + 0.22, y + 0.22, 0.74, acid ? K.rose : K.sky, ic, acid ? P.roseD : P.skyD, 0.56);
      T(s, name, x + 1.1, y + 0.18, 2.6, 0.36, { size: 17, bold: true, valign: "middle" });
      T(s, where, x + 1.1, y + 0.54, 2.6, 0.46, { size: 12.5, color: K.inkSoft });
      box(s, x + 0.2, y + 1.12, 3.44, 0.54, acid ? P.roseT : P.skyT, { r: 0.27 });
      T(s, eq, x + 0.2, y + 1.12, 3.44, 0.54, { size: 19, bold: true, align: "center", valign: "middle" });
    }
  }

  // ================================================================ SPEAKER 2
  section("Speaker 2");
  // 6. Strong and weak
  {
    const s = await slide(2, ["CONCEPT 1", P.roseD, "ARRHENIUS · STRENGTH"], "Strong and Weak Acids/Bases",
      "Our notes relate strength to how much the substance dissociates into ions. Complete or very extensive dissociation means a strong acid or base, like HCl in the first beaker. " +
      "Partial dissociation means a weak acid or base: in 0.1 M acetic acid only about 1.3 % of the molecules are ionised. For acids Ka = [H⁺][A⁻] / [HA]; " +
      "for bases Kb = [B⁺][OH⁻] / [BOH]. The larger the dissociation tendency (the larger K), the stronger the electrolyte.");
    T(s, "Strength depends on how much the substance {k:dissociates into ions}.", 0.6, 1.6, 7.6, 0.42, { size: 19, color: K.inkSoft });
    // legend
    let lx = 8.35;
    const legend = [["F49AAE", 0.2, "H⁺"], ["C3AEF0", 0.26, "anion (A⁻)"]];
    for (const [c, d, t] of legend) {
      s.addShape(SH.OVAL, { x: lx, y: 1.81 - d / 2, w: d, h: d, fill: { color: c }, line: { color: "FFFFFF", width: 1 } });
      T(s, t, lx + d + 0.08, 1.64, 1.2, 0.34, { size: 13, color: K.inkSoft, valign: "middle" });
      lx += d + 0.08 + (t.length > 4 ? 1.12 : 0.45);
    }
    s.addShape(SH.OVAL, { x: lx, y: 1.71, w: 0.2, h: 0.2, fill: { color: "F49AAE" }, line: { color: "FFFFFF", width: 1 } });
    s.addShape(SH.OVAL, { x: lx + 0.15, y: 1.68, w: 0.26, h: 0.26, fill: { color: "C3AEF0" }, line: { color: "FFFFFF", width: 1 } });
    T(s, "undissociated HA", lx + 0.5, 1.64, 1.75, 0.34, { size: 13, color: K.inkSoft, valign: "middle" });

    const beakers = [[0.6, "STRONG", K.peach, P.peachD, "beaker_strong.png", "Complete or very extensive dissociation", "e.g. HCl: ≈ 100 % ionised"],
      [4.12, "WEAK", K.lav, P.lavD, "beaker_weak.png", "Partial dissociation", "e.g. 0.1 M CH₃COOH: ≈ 1.3 % ionised"]];
    for (const [x, tag, fill, deep, img, txt, eg] of beakers) {
      card(s, x, 2.2, 3.32, 4.3);
      chip(s, tag, x + 0.25, 2.4, 1.3, 0.38, fill, { size: 13, color: deep });
      s.addImage({ path: A(img), x: x + 0.3, y: 2.88, w: 2.72, h: 2.565, altText: tag === "STRONG" ? "Beaker where every molecule has split into ions" : "Beaker where most molecules stay whole and only a few split into ions" });
      T(s, txt, x + 0.25, 5.5, 2.85, 0.52, { size: 15, bold: true });
      T(s, eg, x + 0.25, 6.05, 2.85, 0.3, { size: 12.5, color: K.inkSoft });
    }
    // Ka / Kb fractions
    const fr = [[2.2, P.roseT, P.roseD, "FOR ACIDS", "a", "[H⁺][A⁻]", "[HA]"], [3.72, P.skyT, P.skyD, "FOR BASES", "b", "[B⁺][OH⁻]", "[BOH]"]];
    for (const [y, tint, deep, lab, sub, num, den] of fr) {
      card(s, 7.75, y, 4.98, 1.32, tint);
      T(s, lab, 8.05, y + 0.14, 2.2, 0.3, { size: 12, bold: true, color: deep, cs: 1.5 });
      T(s, [...kSub(sub, { color: deep }), { text: "  =", options: {} }], 8.05, y + 0.48, 1.4, 0.62, { size: 30, bold: true, valign: "middle" });
      T(s, num, 9.45, y + 0.3, 3.0, 0.48, { size: 24, bold: true, align: "center", valign: "middle" });
      line(s, 9.6, y + 0.79, 2.7, 0, P.ink, 1.5);
      T(s, den, 9.45, y + 0.8, 3.0, 0.48, { size: 24, bold: true, align: "center", valign: "middle" });
    }
    card(s, 7.75, 5.24, 4.98, 1.26, P.peachT);
    await dot(s, 7.98, 5.49, 0.76, K.peach, "lu:LuTrendingUp", P.peachD);
    T(s, "The larger the dissociation tendency, the {p:stronger the electrolyte}.", 8.95, 5.32, 3.6, 0.72, { size: 16, valign: "middle" });
    T(s, [{ text: "bigger K", options: {} }, { text: "a", options: { baseline: -500 } }, { text: " or K", options: {} }, { text: "b", options: { baseline: -500 } }, { text: "  →  stronger acid or base", options: {} }],
      8.95, 6.04, 3.6, 0.32, { size: 12.5, color: K.inkSoft, valign: "middle" });
  }

  // 7. Neutralization
  {
    const s = await slide(2, ["CONCEPT 1", P.roseD, "ARRHENIUS · APPLICATIONS"], "Neutralization and Arrhenius Applications",
      "When an acid reacts with a base we get a salt and water: Acid + Base → Salt + Water, for example HCl + NaOH → NaCl + H₂O. " +
      "The real change is H⁺ + OH⁻ → H₂O. Our notes also show that non-metal oxides (like CO₂ and SO₃) form acidic substances with water, " +
      "while metal oxides (like CaO and Na₂O) form basic substances. So the Arrhenius concept is useful for many reactions occurring in water.");
    card(s, 0.6, 1.62, 12.13, 2.45);
    T(s, "NEUTRALIZATION", 0.9, 1.78, 4, 0.3, { size: 12, bold: true, color: P.muted, cs: 2 });
    T(s, "net change:  {k:H⁺ + OH⁻ → H₂O}", 7.6, 1.76, 4.85, 0.34, { size: 14, color: K.inkSoft, align: "right" });
    const cols = [["flask_acid.png", "Acid", "HCl", P.roseD], ["flask_base.png", "Base", "NaOH", P.skyD], ["flask_salt.png", "Salt", "NaCl", P.mintD], ["flask_water.png", "Water", "H₂O", P.aquaD]];
    const colW = 2.35, opW = 0.62, start = 0.6 + (12.13 - (4 * colW + 3 * opW)) / 2;
    cols.forEach(([img, lab, f, deep], i) => {
      const x = start + i * (colW + opW);
      s.addImage({ path: A(img), x: x + (colW - 1.0) / 2, y: 1.98, w: 1.0, h: 1.048, altText: `${lab} flask` });
      T(s, lab, x, 3.06, colW, 0.36, { size: 18, bold: true, color: deep, align: "center" });
      T(s, f, x, 3.42, colW, 0.48, { size: 24, bold: true, align: "center" });
      if (i < 3) T(s, i === 1 ? "→" : "+", x + colW, 2.62, opW, 0.8, { size: 34, bold: true, color: P.muted, align: "center", valign: "middle" });
    });
    const ox = [[0.6, P.roseT, K.rose, P.roseD, "lu:LuCloud", "Non-metal oxides → {a:acidic} substances", ["CO₂ + H₂O → H₂CO₃", "SO₃ + H₂O → H₂SO₄"]],
      [6.81, P.skyT, K.sky, P.skyD, "lu:LuGem", "Metal oxides → {b:basic} substances", ["CaO + H₂O → Ca(OH)₂", "Na₂O + H₂O → 2NaOH"]]];
    for (const [x, tint, fill, deep, ic, head, eqs] of ox) {
      card(s, x, 4.28, 5.92, 1.58, tint);
      await dot(s, x + 0.25, 4.52, 0.85, fill, ic, deep);
      T(s, head, x + 1.3, 4.38, 4.45, 0.42, { size: 18, bold: true, valign: "middle" });
      T(s, paras(eqs), x + 1.3, 4.84, 4.45, 0.9, { size: 17, color: K.inkSoft, ls: 1.05 });
    }
    box(s, 0.6, 6.03, 12.13, 0.5, P.mintT, { r: 0.25 });
    s.addImage({ data: await icon("lu:LuDroplets", P.mintD), x: 0.8, y: 6.1, w: 0.36, h: 0.36 });
    T(s, "Arrhenius concept is therefore useful for many reactions occurring in water.", 1.3, 6.03, 11.2, 0.5, { size: 16, bold: true, color: P.mintD, valign: "middle" });
  }

  // 8. Limitations of Arrhenius
  {
    const s = await slide(2, ["CONCEPT 1", P.roseD, "ARRHENIUS · LIMITATIONS"], "Limitations of Arrhenius Concept",
      "The Arrhenius concept has three limitations. One: it mainly applies to water solutions; ammonia gas and hydrogen chloride gas react to form NH₄Cl with no water at all. " +
      "Two: substances that are insoluble in water, such as CuO, cannot easily be classified even though they neutralise acids. " +
      "Three: substances that do not generate H⁺ or OH⁻ cannot be classified as acids or bases by this definition; for example NH₃ is a base but has no OH⁻ of its own. " +
      "This leads us to a broader concept: Brønsted–Lowry. Over to Speaker 3.");
    const lim = [["lu:LuDroplets", "Water only", "It mainly applies to aqueous (water) solutions.", "e.g. NH₃(g) + HCl(g) → NH₄Cl(s) is an acid–base reaction with no water at all."],
      ["lu:LuGem", "Insoluble substances", "Substances insoluble in water cannot be easily classified using this concept.", "e.g. CuO neutralises acids, yet it does not dissolve in water."],
      ["lu:LuBan", "No H⁺ or OH⁻", "Substances that do not generate H⁺ or OH⁻ cannot be classified as acids or bases by this definition.", "e.g. NH₃ behaves as a base, though it has no OH⁻ of its own."]];
    for (let i = 0; i < 3; i++) {
      const [ic, head, txt, eg] = lim[i], x = 0.6 + i * (3.84 + 0.305), y = 1.65;
      card(s, x, y, 3.84, 3.45);
      circleNum(s, i + 1, x + 0.25, y + 0.28, 0.44, P.roseT, P.roseD);
      await dot(s, x + 3.84 - 0.25 - 0.8, y + 0.2, 0.8, K.rose, ic, P.roseD);
      T(s, head, x + 0.25, y + 0.9, 3.34, 0.42, { size: 19, bold: true });
      T(s, txt, x + 0.25, y + 1.34, 3.34, 1.0, { size: 15.5 });
      box(s, x + 0.2, y + 2.4, 3.44, 0.88, P.roseT, { r: 0.12 });
      T(s, eg, x + 0.34, y + 2.4, 3.18, 0.88, { size: 12.5, italic: true, color: K.inkSoft, valign: "middle" });
    }
    card(s, 0.6, 5.35, 12.13, 1.15, P.peachT);
    await dot(s, 0.88, 5.5, 0.85, K.peach, "lu:LuSparkles", P.peachD);
    T(s, "This leads us to a broader concept:", 1.95, 5.42, 6, 0.4, { size: 16, color: K.inkSoft, valign: "middle" });
    T(s, "Brønsted–Lowry  →", 1.95, 5.8, 6, 0.55, { size: 26, bold: true, color: P.peachD, valign: "middle" });
  }

  // ================================================================ SPEAKER 3
  section("Speaker 3");
  // 9. Brønsted–Lowry
  {
    const s = await slide(3, ["CONCEPT 2", P.peachD, "BRØNSTED–LOWRY (1923)"], "Brønsted–Lowry Concept",
      "In 1923 Brønsted and Lowry independently gave a broader definition. A Brønsted–Lowry acid is a proton (H⁺) donor, and a Brønsted–Lowry base is a proton (H⁺) acceptor. " +
      "Example: HCl → H⁺ + Cl⁻. HCl donates H⁺, so HCl acts as an acid. Cl⁻ can accept H⁺, so it can act as a base.");
    const y = 1.68, h = 2.3;
    card(s, 0.6, y, 5.0, h, P.roseT);
    await dot(s, 0.9, y + 0.32, 0.95, K.rose, "lu:LuGift", P.roseD);
    T(s, "BRØNSTED–LOWRY ACID", 2.05, y + 0.3, 3.4, 0.34, { size: 13, bold: true, color: P.roseD, cs: 1 });
    T(s, "Proton (H⁺) donor", 2.05, y + 0.66, 3.45, 0.5, { size: 24, bold: true });
    T(s, "gives away H⁺", 2.05, y + 1.18, 3.45, 0.34, { size: 15, color: K.inkSoft });
    let ex = 2.05;
    [["HCl", 0.6], ["H₂SO₄", 0.76], ["CH₃COOH", 1.0], ["NH₄⁺", 0.62]].forEach(([f, w]) => { chip(s, f, ex, y + 1.62, w, 0.44, K.white, { size: 14, line: K.rose, lw: 1.25, r: 0.12 }); ex += w + 0.08; });
    card(s, 7.73, y, 5.0, h, P.skyT);
    await dot(s, 8.03, y + 0.32, 0.95, K.sky, "lu:LuHandHelping", P.skyD);
    T(s, "BRØNSTED–LOWRY BASE", 9.18, y + 0.3, 3.4, 0.34, { size: 13, bold: true, color: P.skyD, cs: 1 });
    T(s, "Proton (H⁺) acceptor", 9.18, y + 0.66, 3.45, 0.5, { size: 24, bold: true });
    T(s, "takes in H⁺", 9.18, y + 1.18, 3.45, 0.34, { size: 15, color: K.inkSoft });
    ["NH₃", "H₂O", "OH⁻", "Cl⁻"].forEach((f, i) => chip(s, f, 9.18 + i * 0.74, y + 1.62, 0.66, 0.44, K.white, { size: 14, line: K.sky, lw: 1.25, r: 0.12 }));
    line(s, 5.72, y + h / 2, 1.9, 0, P.peachD, 3, { end: "triangle" });
    s.addShape(SH.OVAL, { x: 6.2, y: y + h / 2 - 0.47, w: 0.94, h: 0.94, fill: { color: K.peach }, line: { color: K.white, width: 3 }, shadow: softShadow() });
    T(s, "H⁺", 6.2, y + h / 2 - 0.47, 0.94, 0.94, { size: 26, bold: true, align: "center", valign: "middle" });
    T(s, "proton transfer", 5.62, y + h / 2 + 0.55, 2.1, 0.3, { size: 12, italic: true, color: P.peachD, align: "center" });

    card(s, 0.6, 4.25, 12.13, 2.25);
    T(s, "EXAMPLE", 0.9, 4.42, 2, 0.3, { size: 12, bold: true, color: P.muted, cs: 2 });
    chip(s, "HCl", 0.9, 4.88, 1.4, 0.72, K.rose, { size: 26, r: 0.16 });
    T(s, "→", 2.3, 4.88, 0.62, 0.72, { size: 28, bold: true, color: P.muted, align: "center", valign: "middle" });
    chip(s, "H⁺", 2.92, 4.88, 1.05, 0.72, K.peach, { size: 26, r: 0.16 });
    T(s, "+", 3.97, 4.88, 0.5, 0.72, { size: 28, bold: true, color: P.muted, align: "center", valign: "middle" });
    chip(s, "Cl⁻", 4.47, 4.88, 1.2, 0.72, K.sky, { size: 26, r: 0.16 });
    T(s, "acid", 0.9, 5.66, 1.4, 0.3, { size: 13, bold: true, color: P.roseD, align: "center" });
    T(s, "proton", 2.82, 5.66, 1.25, 0.3, { size: 13, bold: true, color: P.peachD, align: "center" });
    T(s, "base", 4.47, 5.66, 1.2, 0.3, { size: 13, bold: true, color: P.skyD, align: "center" });
    s.addShape(SH.OVAL, { x: 6.45, y: 4.73, w: 0.2, h: 0.2, fill: { color: P.roseD }, line: { color: P.roseD, width: 0.5 } });
    T(s, "{k:HCl donates H⁺}, so HCl acts as an {a:acid}.", 6.8, 4.58, 5.7, 0.5, { size: 18, valign: "middle" });
    s.addShape(SH.OVAL, { x: 6.45, y: 5.33, w: 0.2, h: 0.2, fill: { color: P.skyD }, line: { color: P.skyD, width: 0.5 } });
    T(s, "{k:Cl⁻ can accept H⁺}, so it can act as a {b:base}.", 6.8, 5.18, 5.7, 0.5, { size: 18, valign: "middle" });
    T(s, "Proposed independently by J. N. Brønsted (Denmark) and T. M. Lowry (England) in 1923.", 6.45, 5.86, 6.05, 0.4, { size: 12, italic: true, color: P.muted, valign: "middle" });
  }

  // 10. Conjugate pairs
  {
    const s = await slide(3, ["CONCEPT 2", P.peachD, "BRØNSTED–LOWRY"], "Conjugate Acid–Base Pairs",
      "When an acid donates H⁺, it forms its conjugate base. When a base accepts H⁺, it forms its conjugate acid. Example: H₂SO₄ + H₂O ⇌ H₃O⁺ + HSO₄⁻. " +
      "H₂SO₄ and HSO₄⁻ form one conjugate pair; H₂O and H₃O⁺ form the other conjugate pair. Quick check: the two members of a pair differ by exactly one H⁺.");
    card(s, 0.6, 1.62, 5.92, 0.82, P.roseT);
    await dot(s, 0.8, 1.72, 0.62, K.rose, "lu:LuArrowUpRight", P.roseD);
    T(s, paras(["When an acid {a:donates H⁺},", "it forms its {k:conjugate base}."]), 1.6, 1.62, 4.8, 0.82, { size: 17, valign: "middle" });
    card(s, 6.81, 1.62, 5.92, 0.82, P.skyT);
    await dot(s, 7.01, 1.72, 0.62, K.sky, "lu:LuArrowDownLeft", P.skyD);
    T(s, paras(["When a base {b:accepts H⁺},", "it forms its {k:conjugate acid}."]), 7.81, 1.62, 4.8, 0.82, { size: 17, valign: "middle" });
    T(s, "EXAMPLE", 0.6, 2.72, 2, 0.3, { size: 12, bold: true, color: P.muted, cs: 2 });

    const sp = [["H₂SO₄", "Acid", K.rose, P.roseD], ["H₂O", "Base", K.sky, P.skyD], ["H₃O⁺", "Conjugate acid", K.rose, P.roseD], ["HSO₄⁻", "Conjugate base", K.sky, P.skyD]];
    const cw = 2.1, ow = 0.6, x0 = 0.6 + (12.13 - (4 * cw + 3 * ow)) / 2, cy = 3.78, ch = 0.8;
    const cx = (i) => x0 + i * (cw + ow) + cw / 2;
    // pair 2 bracket (above): H2O <-> H3O+
    line(s, cx(1), cy - 0.42, 0, 0.36, P.mintD, 2); line(s, cx(2), cy - 0.42, 0, 0.36, P.mintD, 2); line(s, cx(1), cy - 0.42, cx(2) - cx(1), 0, P.mintD, 2);
    chip(s, "Pair 2:  H₂O / H₃O⁺", (cx(1) + cx(2)) / 2 - 1.15, cy - 0.64, 2.3, 0.44, P.mintT, { size: 13, color: P.mintD, line: P.mintD, lw: 1.25 });
    // pair 1 bracket (below): H2SO4 <-> HSO4-
    const by = cy + ch + 0.5;
    line(s, cx(0), cy + ch + 0.42, 0, by + 0.3 - (cy + ch + 0.42), P.lavD, 2); line(s, cx(3), cy + ch + 0.42, 0, by + 0.3 - (cy + ch + 0.42), P.lavD, 2);
    line(s, cx(0), by + 0.3, cx(3) - cx(0), 0, P.lavD, 2);
    chip(s, "Pair 1:  H₂SO₄ / HSO₄⁻", (cx(0) + cx(3)) / 2 - 1.3, by + 0.08, 2.6, 0.44, P.lavT, { size: 13, color: P.lavD, line: P.lavD, lw: 1.25 });
    sp.forEach(([f, role, fill, deep], i) => {
      const x = x0 + i * (cw + ow);
      chip(s, f, x, cy, cw, ch, fill, { size: 28, r: 0.18 });
      T(s, role, x - 0.25, cy + ch + 0.06, cw + 0.5, 0.32, { size: 14, bold: true, color: deep, align: "center" });
      if (i < 3) T(s, i === 1 ? "⇌" : "+", x + cw, cy, ow, ch, { size: 30, bold: true, color: P.muted, align: "center", valign: "middle" });
    });
    box(s, 0.6, 6.0, 12.13, 0.5, P.butterT, { r: 0.25 });
    s.addImage({ data: await icon("lu:LuLightbulb", P.butterD), x: 0.8, y: 6.07, w: 0.36, h: 0.36 });
    T(s, "Tip: the two members of a conjugate pair differ by exactly {k:one H⁺} (one proton).", 1.3, 6.0, 11.2, 0.5, { size: 16, valign: "middle" });
  }

  // 11. Brønsted–Lowry examples
  {
    const s = await slide(3, ["CONCEPT 2", P.peachD, "BRØNSTED–LOWRY"], "Brønsted–Lowry Examples",
      "Three more examples. Acetic acid and the ammonium ion both give H⁺ to water, so in reactions 1 and 2 water acts as a base. " +
      "With ammonia it is the other way round: water gives H⁺ to NH₃, so in reaction 3 water acts as an acid. The same substance can behave as an acid or a base " +
      "depending on the reaction (such substances are called amphiprotic). This makes the concept broader than Arrhenius. Over to Speaker 4.");
    const W = { "CH₃COOH": 1.47, "H₂O": 0.9, "H₃O⁺": 0.94, "CH₃COO⁻": 1.4, "NH₄⁺": 0.94, "NH₃": 0.9, "OH⁻": 0.9 };
    const rows = [[["CH₃COOH", "a"], ["H₂O", "b"], ["H₃O⁺", "ca"], ["CH₃COO⁻", "cb"]], [["NH₄⁺", "a"], ["H₂O", "b"], ["H₃O⁺", "ca"], ["NH₃", "cb"]],
      [["H₂O", "a"], ["NH₃", "b"], ["NH₄⁺", "ca"], ["OH⁻", "cb"]]];
    const roleTxt = { a: "acid", b: "base", ca: "conj. acid", cb: "conj. base" };
    rows.forEach((row, r) => {
      const y = 1.65 + r * 1.46;
      card(s, 0.6, y, 8.25, 1.3);
      circleNum(s, r + 1, 0.85, y + 0.41, 0.48, K.peach, P.peachD, 15);
      const rowW = row.reduce((a, [f]) => a + W[f], 0) + 3 * 0.5;
      let x = 1.45 + (8.85 - 1.45 - 0.2 - rowW) / 2;
      row.forEach(([f, role], i) => {
        const w = W[f], acidSide = role === "a" || role === "ca";
        chip(s, f, x, y + 0.22, w, 0.6, acidSide ? K.rose : K.sky, { size: 20, r: 0.14, line: f === "H₂O" ? P.butterD : undefined, lw: 2.25 });
        T(s, roleTxt[role], x - 0.2, y + 0.86, w + 0.4, 0.28, { size: 11.5, bold: true, color: acidSide ? P.roseD : P.skyD, align: "center" });
        x += w;
        if (i < 3) { T(s, i === 1 ? "⇌" : "+", x, y + 0.22, 0.5, 0.6, { size: 22, bold: true, color: P.muted, align: "center", valign: "middle" }); x += 0.5; }
      });
    });
    card(s, 9.1, 1.65, 3.63, 4.22, P.butterT);
    await dot(s, 9.38, 1.9, 0.85, K.butter, "lu:LuArrowLeftRight", P.butterD);
    T(s, "Water plays both roles!", 9.38, 2.9, 3.15, 0.45, { size: 20, bold: true });
    T(s, "H₂O is a {b:base} in reactions 1 and 2, but an {a:acid} in reaction 3.", 9.38, 3.38, 3.15, 0.9, { size: 16 });
    T(s, "The same substance can behave as an acid or a base depending on the reaction.", 9.38, 4.32, 3.15, 0.95, { size: 15, color: K.inkSoft });
    T(s, "Such substances are called amphiprotic.", 9.38, 5.3, 3.15, 0.4, { size: 13, italic: true, color: P.muted });
    box(s, 0.6, 6.06, 12.13, 0.46, P.peachT, { r: 0.23 });
    T(s, "This makes the concept {p:broader than Arrhenius}.", 0.9, 6.06, 11.6, 0.46, { size: 16, valign: "middle" });
  }

  // ================================================================ SPEAKER 4
  section("Speaker 4");
  // 12. Brønsted–Lowry limitations
  {
    const s = await slide(4, ["CONCEPT 2", P.peachD, "BRØNSTED–LOWRY · LIMITATIONS"], "Brønsted–Lowry Limitations",
      "The Brønsted–Lowry concept also has limitations. It depends on the transfer of a proton, so reactions that do not involve proton transfer are not explained well, " +
      "and some acid–base behaviour in non-protonic solvents is not explained. BF₃ and AlCl₃ have no hydrogen to donate, yet they act as acids, " +
      "so they require a still broader concept: the Lewis concept, which Speaker 5 will explain. First, the solvent system concept.");
    const lim = [["lu:LuArrowLeftRight", "It depends on transfer of a proton (H⁺)."], ["lu:LuCircleX", "Reactions that do not involve proton transfer are not explained well."],
      ["lu:LuTestTubes", "Some acid–base behaviour in non-protonic solvents is not explained."]];
    for (let i = 0; i < 3; i++) {
      const y = 1.65 + i * 1.15;
      card(s, 0.6, y, 6.75, 1.0);
      await dot(s, 0.82, y + 0.15, 0.7, K.peach, lim[i][0], P.peachD);
      T(s, lim[i][1], 1.75, y, 5.4, 1.0, { size: 17, valign: "middle" });
    }
    card(s, 7.6, 1.65, 5.13, 3.3);
    T(s, "NO H⁺ TO GIVE — YET THEY ACT AS ACIDS", 7.85, 1.8, 4.7, 0.3, { size: 11.5, bold: true, color: P.lavD, cs: 1 });
    s.addImage({ path: A("mol_bf3.png"), x: 7.98, y: 2.12, w: 1.98, h: 1.905, altText: "BF3 molecule: boron with three fluorine atoms" });
    s.addImage({ path: A("mol_alcl3.png"), x: 10.36, y: 2.12, w: 1.98, h: 1.905, altText: "AlCl3 molecule: aluminium with three chlorine atoms" });
    T(s, "BF₃", 7.97, 4.02, 2.0, 0.38, { size: 20, bold: true, align: "center" });
    T(s, "boron trifluoride", 7.87, 4.38, 2.2, 0.3, { size: 12, color: K.inkSoft, align: "center" });
    T(s, "AlCl₃", 10.35, 4.02, 2.0, 0.38, { size: 20, bold: true, align: "center" });
    T(s, "aluminium chloride", 10.25, 4.38, 2.2, 0.3, { size: 12, color: K.inkSoft, align: "center" });
    card(s, 0.6, 5.2, 12.13, 1.3, P.skyT);
    await dot(s, 0.88, 5.42, 0.85, K.sky, "lu:LuAtom", P.skyD);
    T(s, "Examples such as {k:BF₃} and {k:AlCl₃} require a still broader concept.", 1.95, 5.2, 6.4, 1.3, { size: 17, valign: "middle" });
    T(s, paras(["That broader concept is", [{ text: "the Lewis concept  →", options: { bold: true, color: P.skyD, fontSize: 22 } }]]), 8.45, 5.2, 4.05, 1.3, { size: 17, valign: "middle" });
  }

  // 13. Solvent system concept
  {
    const s = await slide(4, ["CONCEPT 3", P.mintD, "SOLVENT SYSTEM (CADY & ELSEY, 1928)"], "Solvent System Concept",
      "The solvent system concept considers the solvent in which the substance is dissolved. When a solvent undergoes self-ionization, it produces a cation and an anion; " +
      "in water, H₂O + H₂O ⇌ H₃O⁺ + OH⁻. A substance that increases the cation character of the solvent acts as an acid, and a substance that increases the anion character acts as a base.");
    T(s, "This concept considers the {k:solvent} in which the substance is dissolved.", 0.6, 1.6, 12.13, 0.42, { size: 19, color: K.inkSoft });
    card(s, 0.6, 2.2, 12.13, 2.2);
    await dot(s, 0.9, 2.45, 0.8, K.mint, "lu:LuWaves", P.mintD);
    T(s, "SELF-IONIZATION", 1.95, 2.4, 4, 0.3, { size: 12, bold: true, color: P.mintD, cs: 2 });
    T(s, "When a solvent undergoes self-ionization, it produces a {a:cation} and an {b:anion}.", 1.95, 2.7, 10.5, 0.42, { size: 18 });
    T(s, "In water:", 1.95, 3.3, 1.4, 0.62, { size: 18, bold: true, valign: "middle" });
    const eq = [["H₂O", K.mint, 1.2], ["+"], ["H₂O", K.mint, 1.2], ["⇌"], ["H₃O⁺", K.rose, 1.35], ["+"], ["OH⁻", K.sky, 1.2]];
    let x = 3.4;
    for (const [t, fill, w] of eq) {
      if (fill) { chip(s, t, x, 3.3, w, 0.62, fill, { size: 22, r: 0.14 }); if (t === "H₃O⁺") T(s, "cation", x, 3.96, w, 0.3, { size: 13, bold: true, color: P.roseD, align: "center" }); if (t === "OH⁻") T(s, "anion", x, 3.96, w, 0.3, { size: 13, bold: true, color: P.skyD, align: "center" }); x += w; }
      else { T(s, t, x, 3.3, 0.55, 0.62, { size: 24, bold: true, color: P.muted, align: "center", valign: "middle" }); x += 0.55; }
    }
    const out = [[0.6, P.roseT, K.rose, P.roseD, "ACID", "A substance increasing the {k:cation} character of the solvent acts as an acid.", "e.g. it raises [H₃O⁺] in water"],
      [6.81, P.skyT, K.sky, P.skyD, "BASE", "A substance increasing the {k:anion} character acts as a base.", "e.g. it raises [OH⁻] in water"]];
    for (const [ox, tint, fill, deep, tag, txt, eg] of out) {
      card(s, ox, 4.65, 5.92, 1.85, tint);
      await dot(s, ox + 0.3, 4.95, 0.8, fill, "lu:LuTrendingUp", deep);
      T(s, tag, ox + 1.35, 4.83, 4.3, 0.36, { size: 18, bold: true, color: deep, cs: 2 });
      T(s, txt, ox + 1.35, 5.2, 4.35, 0.82, { size: 16 });
      T(s, eg, ox + 1.35, 6.04, 4.35, 0.3, { size: 12.5, italic: true, color: K.inkSoft });
    }
  }

  // 14. Solvent examples
  {
    const s = await slide(4, ["CONCEPT 3", P.mintD, "SOLVENT SYSTEM"], "Solvent System – Examples",
      "In water, HCl gives H⁺ / H₃O⁺, so it behaves as an acid, and NaOH gives OH⁻, so it behaves as a base. Liquid ammonia self-ionises: NH₃ + NH₃ ⇌ NH₄⁺ + NH₂⁻. " +
      "So NH₄Cl acts as an acid in ammonia, while KNH₂ acts as a base. The same substance can behave differently in different solvents; for example acetic acid is weak in water " +
      "but behaves as a strong acid in liquid ammonia. Over to Speaker 5.");
    const colsS = [[0.6, P.aquaT, K.white, P.aquaD, "lu:LuDroplet", "In water", "the most familiar solvent", "H₂O + H₂O ⇌ H₃O⁺ + OH⁻",
      "{k:HCl} gives H⁺/H₃O⁺, so it behaves as an acid.", "{k:NaOH} gives OH⁻, so it behaves as a base."],
      [6.81, P.lavT, K.white, P.lavD, "lu:LuFlaskRound", "In liquid ammonia", "NH₃ is a liquid below −33 °C", "NH₃ + NH₃ ⇌ NH₄⁺ + NH₂⁻",
      "{k:NH₄Cl} acts as an acid (it gives NH₄⁺).", "{k:KNH₂} acts as a base (it gives NH₂⁻)."]];
    for (const [x, tint, , deep, ic, head, sub, eq, ac, ba] of colsS) {
      card(s, x, 1.65, 5.92, 3.98, tint);
      await dot(s, x + 0.3, 1.9, 0.8, K.white, ic, deep);
      T(s, head, x + 1.3, 1.88, 4.4, 0.45, { size: 22, bold: true });
      T(s, sub, x + 1.3, 2.33, 4.4, 0.3, { size: 13, color: K.inkSoft });
      box(s, x + 0.3, 2.9, 5.32, 0.62, K.white, { r: 0.31 });
      T(s, eq, x + 0.3, 2.9, 5.32, 0.62, { size: 20, bold: true, align: "center", valign: "middle" });
      chip(s, "ACID", x + 0.3, 3.86, 0.95, 0.42, K.rose, { size: 12, color: P.roseD });
      T(s, ac, x + 1.42, 3.76, 4.3, 0.62, { size: 16, valign: "middle" });
      chip(s, "BASE", x + 0.3, 4.72, 0.95, 0.42, K.sky, { size: 12, color: P.skyD });
      T(s, ba, x + 1.42, 4.62, 4.3, 0.62, { size: 16, valign: "middle" });
    }
    box(s, 0.6, 5.86, 12.13, 0.64, P.mintT, { r: 0.32 });
    s.addImage({ data: await icon("lu:LuShuffle", P.mintD), x: 0.82, y: 5.98, w: 0.4, h: 0.4 });
    T(s, "So, the same substance can behave differently in different solvents.", 1.38, 5.86, 6.7, 0.64, { size: 17, bold: true, color: P.mintD, valign: "middle" });
    T(s, "e.g. CH₃COOH is a weak acid in water, but a strong acid in liquid NH₃.", 8.1, 5.86, 4.45, 0.64, { size: 13, italic: true, color: K.inkSoft, valign: "middle" });
  }

  // ================================================================ SPEAKER 5
  section("Speaker 5");
  // 15. Lewis concept
  {
    const s = await slide(5, ["CONCEPT 4", P.skyD, "LEWIS (G. N. LEWIS, 1923)"], "Lewis Concept",
      "The Lewis concept is based on electron pairs. A Lewis acid is a substance that accepts an electron pair; a Lewis base is a substance that donates an electron pair. " +
      "Example: Ag⁺ + 2NH₃ → [Ag(NH₃)₂]⁺. Each NH₃ donates its lone pair of electrons to silver, so NH₃ is the Lewis base; Ag⁺ accepts the electron pairs, so it is the Lewis acid.");
    const defs = [[0.6, P.roseT, K.rose, P.roseD, "lu:LuMagnet", "LEWIS ACID", ["a substance that {a:accepts}", "an electron pair"]],
      [6.81, P.skyT, K.sky, P.skyD, "lu:LuHandHelping", "LEWIS BASE", ["a substance that {b:donates}", "an electron pair"]]];
    for (const [x, tint, fill, deep, ic, lab, txt] of defs) {
      card(s, x, 1.65, 5.92, 1.55, tint);
      await dot(s, x + 0.3, 1.95, 0.95, fill, ic, deep);
      T(s, lab, x + 1.5, 1.82, 4.2, 0.32, { size: 13, bold: true, color: deep, cs: 1.5 });
      T(s, paras(txt), x + 1.5, 2.14, 4.25, 0.9, { size: 20 });
    }
    card(s, 0.6, 3.45, 12.13, 3.05);
    T(s, "EXAMPLE", 0.9, 3.62, 2, 0.3, { size: 12, bold: true, color: P.muted, cs: 2 });
    T(s, "Ag⁺ + 2NH₃ → [Ag(NH₃)₂]⁺", 3.0, 3.56, 7.33, 0.5, { size: 24, bold: true, align: "center", valign: "middle" });
    T(s, "{l::} = lone pair of electrons", 9.4, 3.6, 3.05, 0.34, { size: 12.5, color: K.inkSoft, align: "right", valign: "middle" });
    const yy = 4.3, hh = 0.72;
    const lp = (a, b) => [{ text: a, options: {} }, { text: b, options: { color: P.lavD } }];
    chip(s, lp("H₃N", ":"), 1.25, yy, 1.45, hh, K.sky, { size: 26, r: 0.16 });
    line(s, 2.78, yy + hh / 2, 1.0, 0, P.lavD, 2.5, { end: "triangle" });
    chip(s, "Ag⁺", 3.86, yy, 1.25, hh, K.rose, { size: 26, r: 0.16 });
    line(s, 5.19, yy + hh / 2, 1.0, 0, P.lavD, 2.5, { begin: "triangle" });
    chip(s, [{ text: ":", options: { color: P.lavD } }, { text: "NH₃", options: {} }], 6.27, yy, 1.45, hh, K.sky, { size: 26, r: 0.16 });
    T(s, "→", 7.82, yy, 0.7, hh, { size: 30, bold: true, color: P.muted, align: "center", valign: "middle" });
    chip(s, "[H₃N→Ag←NH₃]⁺", 8.62, yy, 3.4, hh, K.lav, { size: 24, r: 0.16 });
    T(s, "donor (base)", 1.05, yy + hh + 0.04, 1.85, 0.28, { size: 12, italic: true, color: P.skyD, align: "center" });
    T(s, "acceptor (acid)", 3.56, yy + hh + 0.04, 1.85, 0.28, { size: 12, italic: true, color: P.roseD, align: "center" });
    T(s, "donor (base)", 6.07, yy + hh + 0.04, 1.85, 0.28, { size: 12, italic: true, color: P.skyD, align: "center" });
    T(s, "complex ion", 8.62, yy + hh + 0.04, 3.4, 0.28, { size: 12, italic: true, color: P.lavD, align: "center" });
    s.addShape(SH.OVAL, { x: 0.95, y: 5.66, w: 0.2, h: 0.2, fill: { color: P.skyD }, line: { color: P.skyD, width: 0.5 } });
    T(s, "{k:NH₃} donates an electron pair, so it is the {b:Lewis base}.", 1.28, 5.48, 5.2, 0.6, { size: 16, valign: "middle" });
    s.addShape(SH.OVAL, { x: 6.75, y: 5.66, w: 0.2, h: 0.2, fill: { color: P.roseD }, line: { color: P.roseD, width: 0.5 } });
    T(s, "{k:Ag⁺} accepts the electron pair, so it is the {a:Lewis acid}.", 7.08, 5.48, 5.4, 0.6, { size: 16, valign: "middle" });
  }

  // 16. Common Lewis acids and bases
  {
    const s = await slide(5, ["CONCEPT 4", P.skyD, "LEWIS"], "Common Lewis Acids and Bases",
      "Lewis acids include simple cations such as Ag⁺ and Cu²⁺, and compounds such as BF₃ and AlCl₃, which can accept an electron pair. " +
      "Lewis bases include anions such as OH⁻ and the halide ions, and molecules with lone pairs such as NH₃ and H₂O. " +
      "That is why the Lewis concept explains many coordination-compound reactions; for example Cu²⁺ and ammonia form the deep-blue complex [Cu(NH₃)₄]²⁺.");
    const colsL = [[0.6, P.roseT, K.rose, P.roseD, "lu:LuMagnet", "Lewis acids", "electron-pair acceptors",
      [["Simple cations", ["Ag⁺", "Cu²⁺"]], ["Compounds that can accept an electron pair", ["BF₃", "AlCl₃"]]]],
      [6.81, P.skyT, K.sky, P.skyD, "lu:LuHandHelping", "Lewis bases", "electron-pair donors",
      [["Anions: OH⁻ and halide ions", ["OH⁻", "F⁻", "Cl⁻", "Br⁻", "I⁻"]], ["Molecules with lone pairs", ["NH₃", "H₂O"]]]]];
    for (const [x, tint, fill, deep, ic, head, sub, groups] of colsL) {
      card(s, x, 1.65, 5.92, 3.75, tint);
      await dot(s, x + 0.3, 1.9, 0.78, fill, ic, deep);
      T(s, head, x + 1.25, 1.88, 4.4, 0.45, { size: 22, bold: true, color: deep });
      T(s, sub, x + 1.25, 2.32, 4.4, 0.3, { size: 13, color: K.inkSoft });
      groups.forEach(([g, items], gi) => {
        const gy = 2.92 + gi * 1.18;
        T(s, g, x + 0.3, gy, 5.4, 0.32, { size: 15, bold: true });
        let cx = x + 0.3;
        for (const it of items) {
          const w = it.length > 3 ? 1.25 : 0.95;
          chip(s, it, cx, gy + 0.38, w, 0.54, K.white, { size: 20, r: 0.14, line: fill, lw: 1.5 });
          cx += w + 0.14;
        }
      });
    }
    s.addImage({ path: A("mol_bf3.png"), x: 4.72, y: 1.8, w: 1.5, h: 1.443, altText: "BF3 molecule" });
    T(s, "B has only 6 valence e⁻", 4.3, 3.3, 2.1, 0.28, { size: 11.5, italic: true, color: K.inkSoft, align: "center" });
    card(s, 0.6, 5.62, 12.13, 0.88, P.lavT);
    await dot(s, 0.82, 5.75, 0.62, K.lav, "lu:LuOrbit", P.lavD);
    T(s, "The Lewis concept explains many {l:coordination-compound} reactions", 1.62, 5.62, 6.1, 0.88, { size: 17, bold: true, valign: "middle" });
    box(s, 7.85, 5.77, 4.68, 0.58, K.white, { r: 0.29 });
    T(s, "Cu²⁺ + 4NH₃ → [Cu(NH₃)₄]²⁺", 7.85, 5.77, 4.68, 0.58, { size: 18, bold: true, align: "center", valign: "middle" });
  }

  // 17. Advantages and limitation
  {
    const s = await slide(5, ["CONCEPT 4", P.skyD, "LEWIS"], "Advantages and Limitation of Lewis Concept",
      "Advantages: the Lewis concept explains acid–base reactions that do not involve proton transfer, helps explain coordination compound formation, " +
      "and explains the acid–base properties of many metallic and non-metallic compounds. Limitation: it does not easily explain the relative strength of acids and bases. " +
      "Overall, it is a very broad acid–base concept. Over to Speaker 6.");
    card(s, 0.6, 1.65, 7.35, 3.75, P.mintT);
    await dot(s, 0.9, 1.88, 0.7, K.mint, "lu:LuCircleCheck", P.mintD);
    T(s, "Advantages", 1.78, 1.88, 4, 0.7, { size: 22, bold: true, color: P.mintD, valign: "middle" });
    const adv = ["It explains acid–base reactions that {k:do not involve proton transfer}.", "It helps explain {k:coordination compound} formation.",
      "It explains acid–base properties of many {k:metallic and non-metallic} compounds."];
    for (let i = 0; i < 3; i++) {
      const y = 2.75 + i * 0.84;
      s.addImage({ data: await icon("lu:LuCheck", P.mintD), x: 0.95, y: y + 0.22, w: 0.36, h: 0.36 });
      T(s, adv[i], 1.48, y, 6.25, 0.8, { size: 17, valign: "middle" });
    }
    card(s, 8.2, 1.65, 4.53, 3.75, P.roseT);
    await dot(s, 8.5, 1.88, 0.7, K.rose, "lu:LuCircleX", P.roseD);
    T(s, "Limitation", 9.38, 1.88, 3.2, 0.7, { size: 22, bold: true, color: P.roseD, valign: "middle" });
    T(s, "However, the concept does not easily explain the {k:relative strength} of acids and bases.", 8.5, 2.78, 3.98, 1.35, { size: 17 });
    s.addImage({ data: await icon("lu:LuScale", "F4A3B4"), x: 11.35, y: 4.12, w: 1.05, h: 1.05 });
    card(s, 0.6, 5.62, 12.13, 0.88, P.skyT);
    T(s, "Overall, it is a {b:very broad} acid–base concept.", 0.95, 5.62, 7.2, 0.88, { size: 20, bold: true, valign: "middle" });
    const bars = [[K.rose, 0.26], [K.peach, 0.38], [K.mint, 0.5], [K.sky, 0.62]];
    bars.forEach(([c, hb], i) => box(s, 9.05 + i * 0.6, 6.33 - hb, 0.48, hb, c, { r: 0.06, line: i === 3 ? P.skyD : undefined, lw: 1.5 }));
    T(s, "← Lewis: the broadest", 11.5, 5.62, 1.15, 0.88, { size: 11.5, bold: true, color: P.skyD, valign: "middle" });
  }

  // ================================================================ SPEAKER 6
  section("Speaker 6");
  // 18. Titration
  {
    const s = await slide(6, ["APPLICATION", P.lavD, "ACID–BASE TITRATION"], "Acid–Base Titration",
      "Acid–base titration is also called neutralization titration. It is used to study or determine the amount or concentration of an acid or a base. " +
      "Our notes use HCl vs NaOH and CH₃COOH vs NaOH. The methods mentioned are classical titration (with an indicator), pH-metry, potentiometry and conductometry. " +
      "A titration curve shows how pH changes as one solution is added to another; the next slide shows one. With phenolphthalein, the end point appears as a faint pink colour.");
    card(s, 0.6, 1.65, 4.0, 4.85, P.lavT);
    s.addImage({ path: A("burette.png"), x: 1.42, y: 1.8, w: 2.36, h: 3.96, altText: "Burette dripping NaOH into a conical flask with faint pink solution" });
    T(s, paras(["Phenolphthalein turns {a:faint pink}", "at the end point"]), 0.85, 5.82, 3.5, 0.55, { size: 13, italic: true, color: K.inkSoft, align: "center", valign: "middle" });
    await dot(s, 4.9, 1.68, 0.62, K.lav, "lu:LuFlaskConical", P.lavD);
    T(s, "Also called {k:neutralization titration}.", 5.7, 1.68, 7.0, 0.62, { size: 18, valign: "middle" });
    await dot(s, 4.9, 2.45, 0.62, K.lav, "lu:LuScale", P.lavD);
    T(s, "Used to study or determine the {k:amount / concentration} of an acid or base.", 5.7, 2.43, 7.0, 0.66, { size: 18, valign: "middle" });
    T(s, "EXAMPLES FROM THE NOTES", 4.9, 3.27, 5, 0.3, { size: 12, bold: true, color: P.muted, cs: 2 });
    const exs = [[4.9, 3.84, "HCl  vs  NaOH", "strong acid · strong base"], [8.89, 3.84, "CH₃COOH  vs  NaOH", "weak acid · strong base"]];
    for (const [x, w, a, b] of exs) {
      box(s, x, 3.6, w, 0.74, K.white, { r: 0.16, shadow: true, line: "ECE7F6" });
      T(s, a, x + 0.2, 3.62, w - 0.4, 0.4, { size: 17, bold: true, valign: "middle" });
      T(s, b, x + 0.2, 3.99, w - 0.4, 0.3, { size: 12, color: K.inkSoft, valign: "middle" });
    }
    T(s, "METHODS", 4.9, 4.5, 5, 0.3, { size: 12, bold: true, color: P.muted, cs: 2 });
    const meth = [["lu:LuPipette", "Classical titration", "with an indicator"], ["lu:LuGauge", "pH-metry", "pH meter"],
      ["lu:LuZap", "Potentiometry", "electrode potential"], ["lu:LuPlug", "Conductometry", "conductance"]];
    for (let i = 0; i < 4; i++) {
      const x = 4.9 + (i % 2) * 3.99, y = 4.84 + Math.floor(i / 2) * 0.7;
      box(s, x, y, 3.84, 0.58, K.white, { r: 0.14, shadow: true, line: "ECE7F6" });
      s.addImage({ data: await icon(meth[i][0], P.lavD), x: x + 0.14, y: y + 0.1, w: 0.38, h: 0.38 });
      T(s, meth[i][1], x + 0.64, y, 1.9, 0.58, { size: 15, bold: true, valign: "middle" });
      T(s, meth[i][2], x + 2.4, y, 1.36, 0.58, { size: 11.5, color: K.inkSoft, valign: "middle", align: "right" });
    }
    T(s, "A {l:titration curve} shows how pH changes as one solution is added to another  →", 4.9, 6.2, 7.83, 0.32, { size: 14.5, color: K.inkSoft, valign: "middle" });
  }

  // 19. Strong acid – strong base titration
  {
    const s = await slide(6, ["APPLICATION", P.lavD, "TITRATION CURVE"], "Strong Acid–Strong Base Titration",
      "Our example is 10 mL of 0.1 M HCl titrated with 0.1 M NaOH. Both are strong, so they dissociate completely. Before neutralization the solution is acidic and the pH is below 7; " +
      "it starts at pH 1. At the neutralization point, after exactly 10 mL of NaOH, equal amounts have reacted and pH = 7; notice the sudden steep jump around it. " +
      "After the equivalence point, excess NaOH makes the solution basic and the pH rises above 7, levelling off near 12.5.");
    card(s, 0.6, 1.62, 7.65, 4.88);
    T(s, "Example from the notes: {k:10 mL of 0.1 M HCl} titrated with {k:0.1 M NaOH}", 0.85, 1.74, 7.2, 0.38, { size: 14, color: K.inkSoft, valign: "middle" });
    const xs = [];
    for (let v = 0; v <= 9; v += 0.5) xs.push(v);
    xs.push(9.5, 9.8, 9.9, 9.95, 9.98, 9.99, 10, 10.01, 10.02, 10.05, 10.1, 10.2, 10.5);
    for (let v = 11; v <= 20; v += 0.5) xs.push(v);
    const ys = xs.map((v) => +titrationPH(v).toFixed(3));
    const L = { x: 0.1, y: 0.05, w: 0.86, h: 0.76 };
    const cx = 0.75, cy = 2.16, cw = 7.35, ch = 4.24;
    const px = (v) => cx + cw * (L.x + L.w * (v / 20)), py = (ph) => cy + ch * (L.y + L.h * (1 - ph / 14));
    // acidic / basic bands behind the plot
    s.addShape(SH.RECTANGLE, { x: px(0), y: py(7), w: px(20) - px(0), h: py(0) - py(7), fill: { color: P.roseT }, line: { color: P.roseT, width: 0.5 } });
    s.addShape(SH.RECTANGLE, { x: px(0), y: py(14), w: px(20) - px(0), h: py(7) - py(14), fill: { color: P.skyT }, line: { color: P.skyT, width: 0.5 } });
    T(s, "ACIDIC", px(0.4), py(5.2), 1.6, 0.3, { size: 11, bold: true, color: P.roseD, cs: 2 });
    T(s, "BASIC", px(14.6), py(9.2), 1.6, 0.3, { size: 11, bold: true, color: P.skyD, cs: 2, align: "right" });
    s.addChart(pres.charts.SCATTER, [{ name: "Volume of NaOH (mL)", values: xs }, { name: "pH", values: ys }], {
      x: cx, y: cy, w: cw, h: ch, layout: L, chartColors: [P.lavD], lineSize: 3.5, lineDataSymbol: "none",
      valAxisMinVal: 0, valAxisMaxVal: 14, valAxisMajorUnit: 2, catAxisMinVal: 0, catAxisMaxVal: 20, catAxisMajorUnit: 2,
      showValAxisTitle: true, valAxisTitle: "pH", valAxisTitleFontSize: 13, valAxisTitleColor: P.inkSoft, valAxisTitleFontFace: "+mn-lt",
      showCatAxisTitle: true, catAxisTitle: "Volume of 0.1 M NaOH added (mL)", catAxisTitleFontSize: 13, catAxisTitleColor: P.inkSoft, catAxisTitleFontFace: "+mn-lt",
      valAxisLabelColor: P.muted, catAxisLabelColor: P.muted, valAxisLabelFontSize: 12, catAxisLabelFontSize: 12, valAxisLabelFontFace: "+mn-lt", catAxisLabelFontFace: "+mn-lt",
      valGridLine: { color: "E3DDF1", size: 0.75 }, catGridLine: { style: "none" }, valAxisLineShow: false, catAxisLineColor: "CFC7E6",
      showLegend: false, showTitle: false,
    });
    // equivalence point marker
    s.addShape(SH.OVAL, { x: px(10) - 0.12, y: py(7) - 0.12, w: 0.24, h: 0.24, fill: { color: P.mintD }, line: { color: K.white, width: 2 } });
    chip(s, "Equivalence point · pH 7 at 10 mL", px(10) + 0.22, py(7) - 0.2, 2.95, 0.4, P.mintT, { size: 12, color: P.mintD, line: P.mintD, lw: 1 });

    card(s, 8.5, 1.62, 4.23, 1.1, P.butterT);
    T(s, "{k:HCl} and {k:NaOH} are strong acid and strong base, so they {k:dissociate completely}.", 8.75, 1.62, 3.85, 1.1, { size: 15, valign: "middle" });
    const st = [[2.88, P.roseT, K.rose, P.roseD, "pH < 7", "Before neutralization", "The solution is acidic."],
      [4.13, P.mintT, K.mint, P.mintD, "pH = 7", "At the neutralization point", "Equal amounts react."],
      [5.38, P.skyT, K.sky, P.skyD, "pH > 7", "After the equivalence point", "Excess NaOH makes it basic."]];
    for (const [y, tint, fill, deep, badge, head, txt] of st) {
      card(s, 8.5, y, 4.23, 1.12, tint);
      chip(s, badge, 8.72, y + 0.16, 1.1, 0.4, fill, { size: 13, color: deep });
      T(s, head, 9.95, y + 0.16, 2.7, 0.4, { size: 15, bold: true, valign: "middle" });
      T(s, txt, 8.72, y + 0.62, 3.85, 0.38, { size: 14, color: K.inkSoft, valign: "middle" });
    }
  }

  // 20. Quick recap
  {
    const s = await slide(6, ["QUICK RECAP"], "Quick Recap",
      "To recap. Arrhenius: an acid gives H⁺ in water and a base gives OH⁻ in water. Brønsted–Lowry: an acid donates H⁺ and a base accepts H⁺. " +
      "Solvent system: acid or base behaviour depends on the solvent and its ions. Lewis: an acid accepts an electron pair and a base donates an electron pair. " +
      "All four concepts help us understand acid–base behaviour from increasingly broader viewpoints.");
    const rc = [["Arrhenius", "1884 · in water", K.rose, P.roseT, P.roseD, "lu:LuDroplets", "gives H⁺ in water", "gives OH⁻ in water"],
      ["Brønsted–Lowry", "1923 · proton transfer", K.peach, P.peachT, P.peachD, "lu:LuArrowLeftRight", "donates H⁺", "accepts H⁺"],
      ["Solvent System", "1928 · the solvent and its ions", K.mint, P.mintT, P.mintD, "lu:LuWaves", "raises the solvent's cation", "raises the solvent's anion"],
      ["Lewis", "1923 · electron pairs", K.sky, P.skyT, P.skyD, "lu:LuAtom", "accepts an electron pair", "donates an electron pair"]];
    const w = 2.845;
    for (let i = 0; i < 4; i++) {
      const [name, tag, fill, tint, deep, ic, acid, base] = rc[i], x = 0.6 + i * (w + 0.25), y = 1.65;
      card(s, x, y, w, 3.98, tint);
      circleNum(s, i + 1, x + 0.22, y + 0.24, 0.5, fill, deep, 16);
      await dot(s, x + w - 0.22 - 0.6, y + 0.19, 0.6, K.white, ic, deep);
      T(s, name, x + 0.22, y + 0.88, w - 0.4, 0.45, { size: 19, bold: true, valign: "middle" });
      T(s, tag, x + 0.22, y + 1.3, w - 0.4, 0.3, { size: 12, color: K.inkSoft });
      for (const [k, lab, col, txt] of [[0, "ACID", P.roseD, acid], [1, "BASE", P.skyD, base]]) {
        const py2 = y + 1.75 + k * 1.08;
        box(s, x + 0.18, py2, w - 0.36, 0.96, K.white, { r: 0.12 });
        T(s, lab, x + 0.34, py2 + 0.1, 1.5, 0.26, { size: 11, bold: true, color: col, cs: 1.5 });
        T(s, txt, x + 0.34, py2 + 0.36, w - 0.68, 0.56, { size: 15, valign: "top" });
      }
    }
    s.addShape(SH.PENTAGON, { x: 0.6, y: 5.86, w: 12.13, h: 0.64, fill: { color: P.lavT }, line: { color: P.lavT, width: 0.5 } });
    T(s, "All four concepts help us understand acid–base behaviour from {l:increasingly broader viewpoints}.", 0.9, 5.86, 11.2, 0.64, { size: 16, valign: "middle" });
  }

  // ================================================================ 21. THANK YOU
  section("Closing");
  {
    const s = pres.addSlide({ masterName: "CLOSING", sectionTitle: currentSection });
    s.addText("Thank You!", { placeholder: "title" });
    T(s, "Any questions?", 0.8, 3.3, 6.5, 0.7, { size: 34, bold: true, color: P.lavD, valign: "middle" });
    T(s, "Acid–Base Concepts  |  F.Y. B.Sc. Inorganic Chemistry", 0.8, 4.1, 6.8, 0.42, { size: 17, color: K.inkSoft, valign: "middle" });
    box(s, 0.8, 4.85, 4.2, 0.56, K.white, { r: 0.28, shadow: true });
    T(s, "Keep calm & stay neutral  ·  pH 7", 0.8, 4.85, 4.2, 0.56, { size: 15, bold: true, color: P.mintD, align: "center", valign: "middle" });
    T(s, "FROM ALL SIX OF US", 0.8, 5.98, 3, 0.28, { size: 11, bold: true, color: P.muted, cs: 2 });
    for (let i = 0; i < 6; i++) chip(s, `Speaker ${i + 1}`, 0.8 + i * 1.22, 6.32, 1.12, 0.4, SPK[i], { size: 12 });
    s.addImage({ path: A("closing.png"), x: 8.1, y: 1.0, w: 4.68, h: 5.2, altText: "Pastel flask with rising bubbles and little hearts" });
    s.addShape(SH.OVAL, { x: 8.3, y: 1.15, w: 1.0, h: 1.0, fill: { color: K.white }, line: { color: P.lav, width: 1.5 }, shadow: softShadow() });
    T(s, "?", 8.3, 1.15, 1.0, 1.0, { size: 40, bold: true, color: P.lavD, align: "center", valign: "middle" });
    s.addNotes("All speakers: Thank you for listening! We are happy to take any questions.");
  }

  await pres.writeFile({ fileName: OUT });
  await postprocess(OUT, THEME);
  console.log("wrote", OUT);
}

build().catch((e) => { console.error(e); process.exit(1); });
