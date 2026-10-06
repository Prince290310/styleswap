// Pastel lab illustrations, drawn as SVG and rasterised with sharp.
const fs = require("fs");
const path = require("path");
const sharp = require("sharp");
const { P } = require("./palette");

const OUT = path.join(__dirname, "assets");
fs.mkdirSync(OUT, { recursive: true });

const h = (c) => "#" + c;
const GLASS = h(P.glass);
const svg = (w, ht, body) =>
  `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${ht}" viewBox="0 0 ${w} ${ht}">${body}</svg>`;

// ---------- small building blocks ----------
const plus = (cx, cy, s, col = "#FFFFFF") =>
  `<rect x="${cx - s}" y="${cy - s * 0.22}" width="${2 * s}" height="${s * 0.44}" rx="${s * 0.2}" fill="${col}"/>` +
  `<rect x="${cx - s * 0.22}" y="${cy - s}" width="${s * 0.44}" height="${2 * s}" rx="${s * 0.2}" fill="${col}"/>`;
const minus = (cx, cy, s, col = "#FFFFFF") =>
  `<rect x="${cx - s}" y="${cy - s * 0.22}" width="${2 * s}" height="${s * 0.44}" rx="${s * 0.2}" fill="${col}"/>`;
const bubble = (cx, cy, r, stroke = GLASS, op = 0.75) =>
  `<circle cx="${cx}" cy="${cy}" r="${r}" fill="#FFFFFF" fill-opacity="${op}" stroke="${stroke}" stroke-width="${Math.max(2, r / 5)}"/>` +
  `<circle cx="${cx - r * 0.35}" cy="${cy - r * 0.35}" r="${r * 0.22}" fill="#FFFFFF"/>`;
const label = (x, y, txt, size, col = h(P.ink), weight = 700, anchor = "middle") =>
  `<text x="${x}" y="${y}" font-family="Carlito, Calibri, sans-serif" font-size="${size}" font-weight="${weight}" fill="${col}" text-anchor="${anchor}" dominant-baseline="central">${txt}</text>`;
// heart with bottom tip at (x, y + s) and lobes around y - 0.35s
const heart = (x, y, s, fill) =>
  `<path d="M${x},${y + s} C${x - 1.4 * s},${y + 0.1 * s} ${x - 0.9 * s},${y - 1.0 * s} ${x},${y - 0.35 * s} ` +
  `C${x + 0.9 * s},${y - 1.0 * s} ${x + 1.4 * s},${y + 0.1 * s} ${x},${y + s} Z" fill="${fill}"/>`;
const ion = (cx, cy, r, fill, stroke, main, sign) =>
  `<circle cx="${cx}" cy="${cy}" r="${r}" fill="${fill}" stroke="${stroke}" stroke-width="5"/>` +
  `<circle cx="${cx - r * 0.42}" cy="${cy - r * 0.45}" r="${r * 0.16}" fill="#FFFFFF" fill-opacity="0.85"/>` +
  label(cx - r * 0.12, cy + r * 0.04, main, r * 0.78, h(P.ink)) +
  (sign === "+" ? plus(cx + r * 0.5, cy - r * 0.36, r * 0.17, h(P.ink)) : minus(cx + r * 0.52, cy - r * 0.36, r * 0.17, h(P.ink)));

// Erlenmeyer flask. cx = centre, top = rim y, bot = base y, scale = 1 for a ~360px wide body
function flask(cx, top, bot, liquid, k = 1, liquidFrac = 0.55) {
  const nw = 40 * k, bw = 175 * k, neckEnd = top + (bot - top) * 0.33, cr = 28 * k;
  const body = `M${cx - nw},${top} L${cx - nw},${neckEnd} L${cx - bw + 8 * k},${bot - cr} Q${cx - bw - 6 * k},${bot} ${cx - bw + cr},${bot} ` +
    `L${cx + bw - cr},${bot} Q${cx + bw + 6 * k},${bot} ${cx + bw - 8 * k},${bot - cr} L${cx + nw},${neckEnd} L${cx + nw},${top}`;
  const ly = bot - (bot - neckEnd) * liquidFrac;
  const t = (ly - neckEnd) / (bot - cr - neckEnd);
  const lw = nw + (bw - 8 * k - nw) * t - 7 * k;
  const liq = `M${cx - lw},${ly} L${cx - bw + 15 * k},${bot - cr} Q${cx - bw + 2 * k},${bot - 7 * k} ${cx - bw + cr + 4 * k},${bot - 7 * k} ` +
    `L${cx + bw - cr - 4 * k},${bot - 7 * k} Q${cx + bw - 2 * k},${bot - 7 * k} ${cx + bw - 15 * k},${bot - cr} L${cx + lw},${ly} Z`;
  return `<path d="${body} Z" fill="#FFFFFF" fill-opacity="0.7"/>` +
    `<path d="${liq}" fill="${liquid}"/>` +
    `<ellipse cx="${cx}" cy="${ly}" rx="${lw}" ry="${9 * k}" fill="#FFFFFF" fill-opacity="0.45"/>` +
    `<circle cx="${cx - 40 * k}" cy="${ly + 55 * k}" r="${9 * k}" fill="#FFFFFF" fill-opacity="0.75"/>` +
    `<circle cx="${cx + 35 * k}" cy="${ly + 85 * k}" r="${6 * k}" fill="#FFFFFF" fill-opacity="0.75"/>` +
    `<circle cx="${cx + 5 * k}" cy="${ly + 35 * k}" r="${5 * k}" fill="#FFFFFF" fill-opacity="0.7"/>` +
    `<path d="${body}" fill="none" stroke="${GLASS}" stroke-width="${6 * k}" stroke-linejoin="round"/>` +
    `<line x1="${cx - nw - 1 * k}" y1="${neckEnd + 40 * k}" x2="${cx - bw + 45 * k}" y2="${bot - 60 * k}" stroke="#FFFFFF" stroke-width="${9 * k}" stroke-linecap="round" opacity="0.85"/>` +
    `<ellipse cx="${cx}" cy="${top}" rx="${nw + 12 * k}" ry="${11 * k}" fill="#FFFFFF" stroke="${GLASS}" stroke-width="${6 * k}"/>`;
}

// Beaker (open top, spout on the left). x0..x1 wide, top..bot tall
function beaker(x0, x1, top, bot, liquid, liquidTop) {
  const r = 34;
  const outline = `M${x0 - 18},${top - 6} Q${x0},${top} ${x0},${top + 22} L${x0},${bot - r} Q${x0},${bot} ${x0 + r},${bot} L${x1 - r},${bot} Q${x1},${bot} ${x1},${bot - r} L${x1},${top}`;
  let s = `<path d="${outline} Z" fill="#FFFFFF" fill-opacity="0.7"/>`;
  s += `<path d="M${x0 + 7},${liquidTop} L${x0 + 7},${bot - r} Q${x0 + 7},${bot - 7} ${x0 + r},${bot - 7} L${x1 - r},${bot - 7} Q${x1 - 7},${bot - 7} ${x1 - 7},${bot - r} L${x1 - 7},${liquidTop} Z" fill="${liquid}"/>`;
  s += `<ellipse cx="${(x0 + x1) / 2}" cy="${liquidTop}" rx="${(x1 - x0) / 2 - 7}" ry="9" fill="#FFFFFF" fill-opacity="0.5"/>`;
  for (let i = 0; i < 5; i++) {
    const y = top + 50 + i * ((bot - top - 110) / 4);
    s += `<line x1="${x1 - (i % 2 ? 34 : 54)}" y1="${y}" x2="${x1 - 10}" y2="${y}" stroke="${GLASS}" stroke-width="5" stroke-linecap="round"/>`;
  }
  s += `<path d="${outline}" fill="none" stroke="${GLASS}" stroke-width="7" stroke-linejoin="round" stroke-linecap="round"/>`;
  s += `<line x1="${x0 + 26}" y1="${top + 45}" x2="${x0 + 26}" y2="${bot - 55}" stroke="#FFFFFF" stroke-width="10" stroke-linecap="round" opacity="0.85"/>`;
  return s;
}

// ---------- 1. backgrounds ----------
function blobBg(blobs, extras = "") {
  const W = 2667, H = 1500;
  let defs = "<defs>";
  let body = `<rect width="${W}" height="${H}" fill="#FBF8FF"/>`;
  blobs.forEach(([x, y, r, c, o], i) => {
    defs += `<radialGradient id="g${i}" cx="0.5" cy="0.5" r="0.5"><stop offset="0" stop-color="#${c}" stop-opacity="${o}"/>` +
      `<stop offset="0.6" stop-color="#${c}" stop-opacity="${o * 0.55}"/><stop offset="1" stop-color="#${c}" stop-opacity="0"/></radialGradient>`;
    body += `<circle cx="${x * W}" cy="${y * H}" r="${r * W}" fill="url(#g${i})"/>`;
  });
  defs += "</defs>";
  return svg(W, H, defs + body + extras);
}
const hexagon = (cx, cy, r, stroke, op) => {
  const pts = [];
  for (let i = 0; i < 6; i++) { const a = Math.PI / 6 + (i * Math.PI) / 3; pts.push(`${cx + r * Math.cos(a)},${cy + r * Math.sin(a)}`); }
  return `<polygon points="${pts.join(" ")}" fill="none" stroke="${stroke}" stroke-width="5" stroke-opacity="${op}" stroke-linejoin="round"/>`;
};
const titleExtras =
  hexagon(2420, 190, 70, "#FFFFFF", 0.95) + hexagon(2541, 260, 70, "#FFFFFF", 0.95) + hexagon(2541, 400, 70, "#FFFFFF", 0.7) +
  hexagon(1560, 1425, 60, "#FFFFFF", 0.9) + hexagon(1664, 1485, 60, "#FFFFFF", 0.7) +
  bubble(1520, 120, 26, "#FFFFFF", 0.5) + bubble(1600, 205, 14, "#FFFFFF", 0.5) + bubble(1280, 1400, 22, "#FFFFFF", 0.5) +
  bubble(2600, 1000, 30, "#FFFFFF", 0.5) + bubble(90, 520, 18, "#FFFFFF", 0.5);

// ---------- 2. hero: test-tube rack in universal-indicator pastels + flask + beaker ----------
function hero() {
  const W = 1200, H = 1100;
  const tubes = ["F7A9B8", "FFC3A0", "FFE49A", "C9E9B4", "A9DFD8", "AFCBF5", "CDB6F2"];
  let s = `<ellipse cx="600" cy="1052" rx="540" ry="30" fill="#B9A9E0" fill-opacity="0.28"/>`;
  s += `<rect x="170" y="928" width="860" height="56" rx="22" fill="#EADFFB" stroke="#C9B8EF" stroke-width="5"/>`;
  s += `<rect x="205" y="610" width="40" height="322" rx="12" fill="#F1E9FD" stroke="#C9B8EF" stroke-width="5"/>`;
  s += `<rect x="955" y="610" width="40" height="322" rx="12" fill="#F1E9FD" stroke="#C9B8EF" stroke-width="5"/>`;
  tubes.forEach((c, i) => {
    const cx = 300 + i * 100, top = 205, bot = 905, r = 35, lr = 29, yl = 455 + [0, 30, 10, 40, 15, 35, 5][i];
    s += `<path d="M${cx - r},${top} L${cx - r},${bot - r} A${r},${r} 0 0 0 ${cx + r},${bot - r} L${cx + r},${top} Z" fill="#FFFFFF" fill-opacity="0.7"/>`;
    s += `<path d="M${cx - lr},${yl} L${cx - lr},${bot - r} A${lr},${lr} 0 0 0 ${cx + lr},${bot - r} L${cx + lr},${yl} Z" fill="#${c}"/>`;
    s += `<ellipse cx="${cx}" cy="${yl}" rx="${lr}" ry="7" fill="#FFFFFF" fill-opacity="0.5"/>`;
    s += `<circle cx="${cx - 7}" cy="${yl + 80}" r="7" fill="#FFFFFF" fill-opacity="0.8"/>`;
    s += `<circle cx="${cx + 9}" cy="${yl + 150}" r="5" fill="#FFFFFF" fill-opacity="0.8"/>`;
    s += `<circle cx="${cx - 3}" cy="${yl + 255}" r="8" fill="#FFFFFF" fill-opacity="0.65"/>`;
    s += `<path d="M${cx - r},${top} L${cx - r},${bot - r} A${r},${r} 0 0 0 ${cx + r},${bot - r} L${cx + r},${top}" fill="none" stroke="${GLASS}" stroke-width="5" stroke-linejoin="round"/>`;
    s += `<line x1="${cx - 19}" y1="${top + 35}" x2="${cx - 19}" y2="${bot - 70}" stroke="#FFFFFF" stroke-width="7" stroke-linecap="round" opacity="0.85"/>`;
    s += `<ellipse cx="${cx}" cy="${top}" rx="${r + 8}" ry="10" fill="#FFFFFF" stroke="${GLASS}" stroke-width="5"/>`;
  });
  s += `<rect x="170" y="590" width="860" height="64" rx="22" fill="#F5F0FE" stroke="#C9B8EF" stroke-width="5"/>`;
  tubes.forEach((c, i) => { s += `<circle cx="${300 + i * 100}" cy="622" r="11" fill="#${c}" stroke="#FFFFFF" stroke-width="3"/>`; });
  // front glassware
  s += flask(205, 655, 1040, "#FFB6C6", 0.92, 0.5);
  s += beaker(865, 1150, 770, 1040, "#BCD5F8", 875);
  // floating ions and bubbles
  s += ion(115, 300, 62, "#FFD0D9", "#F4A3B4", "H", "+");
  s += ion(1085, 250, 66, "#D2E4FB", "#A9C8F2", "OH", "-");
  s += bubble(250, 560, 15) + bubble(185, 505, 10) + bubble(232, 452, 7);
  s += bubble(1035, 690, 13) + bubble(1090, 640, 9);
  s += bubble(600, 120, 16) + bubble(680, 80, 10) + bubble(520, 70, 8);
  s += heart(1000, 420, 22, "#FFC6D0") + heart(170, 150, 16, "#DCCDF7");
  return svg(W, H, s);
}

// ---------- 3. decorative bubble cluster (content-slide corner) ----------
function corner() {
  const W = 840, H = 630;
  let s = "";
  s += `<circle cx="760" cy="40" r="250" fill="#${P.lav}" fill-opacity="0.55"/>`;
  s += `<circle cx="520" cy="-10" r="120" fill="#${P.rose}" fill-opacity="0.6"/>`;
  s += `<circle cx="640" cy="330" r="80" fill="#${P.mint}" fill-opacity="0.75"/>`;
  s += `<circle cx="790" cy="420" r="45" fill="#${P.sky}" fill-opacity="0.85"/>`;
  s += `<circle cx="470" cy="190" r="36" fill="#${P.peach}" fill-opacity="0.8"/>`;
  s += `<circle cx="560" cy="470" r="20" fill="#${P.butter}" fill-opacity="0.95"/>`;
  [[640, 330, 80], [790, 420, 45], [470, 190, 36], [560, 470, 20]].forEach(([x, y, r]) => {
    s += `<circle cx="${x - r * 0.38}" cy="${y - r * 0.38}" r="${r * 0.2}" fill="#FFFFFF" fill-opacity="0.8"/>`;
  });
  return svg(W, H, s);
}

// ---------- 4. small flasks for the neutralisation equation ----------
const smallFlask = (liq) => svg(420, 440, flask(210, 50, 420, liq, 1.0, 0.55));

// ---------- 5. strong vs weak beakers ----------
function particleBeaker(kind) {
  const W = 700, H = 660;
  let s = beaker(95, 605, 95, 625, "#EEF6FD", 205);
  const hplus = (x, y) => `<circle cx="${x}" cy="${y}" r="25" fill="#F49AAE" stroke="#FFFFFF" stroke-width="4"/>` + plus(x, y, 11);
  const anion = (x, y) => `<circle cx="${x}" cy="${y}" r="33" fill="#C3AEF0" stroke="#FFFFFF" stroke-width="4"/>` + minus(x, y, 13);
  const molecule = (x, y, a) => {
    const dx = Math.cos(a) * 46, dy = Math.sin(a) * 46;
    return `<circle cx="${x + dx}" cy="${y + dy}" r="25" fill="#F49AAE" stroke="#FFFFFF" stroke-width="4"/>` +
      `<circle cx="${x}" cy="${y}" r="33" fill="#C3AEF0" stroke="#FFFFFF" stroke-width="4"/>`;
  };
  if (kind === "strong") {
    [[190, 280], [330, 300], [470, 270], [240, 410], [400, 430], [530, 400], [190, 540], [345, 555], [500, 540]].forEach(([x, y], i) => {
      s += i % 2 === 0 ? anion(x, y) : hplus(x, y);
    });
    [[275, 345], [455, 350], [300, 480], [455, 490], [560, 300]].forEach(([x, y], i) => { s += i % 2 ? anion(x, y) : hplus(x, y); });
  } else {
    [[200, 290, 0.3], [370, 275, 2.8], [520, 300, 1.2], [230, 430, 5.6], [390, 420, 0.9], [200, 560, 4.4], [360, 560, 3.3], [520, 540, 5.0]].forEach(([x, y, a]) => { s += molecule(x, y, a); });
    s += hplus(455, 238) + anion(540, 420);
  }
  return svg(W, H, s);
}

// ---------- 6. molecules ----------
function molecule3(center, sub, cfill, cstroke, sfill, sstroke, cr, sr, d, opts = {}) {
  const W = 520, H = 500, cx = 260, cy = 270;
  const angles = opts.angles || [-90, 30, 150];
  let s = "";
  const pos = angles.map((a) => [cx + d * Math.cos((a * Math.PI) / 180), cy + d * Math.sin((a * Math.PI) / 180)]);
  pos.forEach(([x, y]) => { s += `<line x1="${cx}" y1="${cy}" x2="${x}" y2="${y}" stroke="#E2D9F5" stroke-width="30" stroke-linecap="round"/>`; });
  pos.forEach(([x, y]) => {
    s += `<circle cx="${x}" cy="${y}" r="${sr}" fill="${sfill}" stroke="${sstroke}" stroke-width="5"/>`;
    s += `<circle cx="${x - sr * 0.4}" cy="${y - sr * 0.4}" r="${sr * 0.17}" fill="#FFFFFF" fill-opacity="0.85"/>`;
    s += label(x, y + 2, sub, sr * 0.78);
  });
  s += `<circle cx="${cx}" cy="${cy}" r="${cr}" fill="${cfill}" stroke="${cstroke}" stroke-width="5"/>`;
  s += `<circle cx="${cx - cr * 0.4}" cy="${cy - cr * 0.42}" r="${cr * 0.15}" fill="#FFFFFF" fill-opacity="0.85"/>`;
  s += label(cx, cy + 2, center, cr * 0.72);
  if (opts.charge) {
    s += `<circle cx="${cx + 135}" cy="${cy - 120}" r="34" fill="#${P.roseD}"/>` + plus(cx + 135, cy - 120, 15);
  }
  return svg(W, H, s);
}

// ---------- 7. burette over a conical flask (titration) ----------
function burette() {
  const W = 620, H = 1040;
  let s = `<ellipse cx="300" cy="1005" rx="250" ry="18" fill="#B9A9E0" fill-opacity="0.25"/>`;
  s += `<rect x="70" y="955" width="460" height="38" rx="16" fill="#EADFFB" stroke="#C9B8EF" stroke-width="5"/>`;
  s += `<rect x="458" y="55" width="24" height="905" rx="10" fill="#F1E9FD" stroke="#C9B8EF" stroke-width="5"/>`;
  // burette tube
  s += `<rect x="278" y="40" width="44" height="610" rx="18" fill="#FFFFFF" fill-opacity="0.75"/>`;
  s += `<rect x="284" y="120" width="32" height="524" rx="12" fill="#${P.sky}"/>`;
  s += `<ellipse cx="300" cy="120" rx="16" ry="5" fill="#FFFFFF" fill-opacity="0.6"/>`;
  for (let i = 0; i < 12; i++) {
    const y = 150 + i * 40;
    s += `<line x1="${i % 2 ? 304 : 296}" y1="${y}" x2="320" y2="${y}" stroke="#8E82C2" stroke-width="3" stroke-linecap="round"/>`;
  }
  s += `<rect x="278" y="40" width="44" height="610" rx="18" fill="none" stroke="${GLASS}" stroke-width="5"/>`;
  s += `<line x1="289" y1="70" x2="289" y2="610" stroke="#FFFFFF" stroke-width="5" stroke-linecap="round" opacity="0.9"/>`;
  // clamp
  s += `<rect x="268" y="265" width="64" height="40" rx="12" fill="#E6DCFA" stroke="#C9B8EF" stroke-width="5"/>`;
  s += `<rect x="330" y="273" width="132" height="24" rx="10" fill="#E6DCFA" stroke="#C9B8EF" stroke-width="5"/>`;
  // stopcock and tip
  s += `<path d="M288,648 L312,648 L312,700 L306,748 L294,748 L288,700 Z" fill="#FFFFFF" stroke="${GLASS}" stroke-width="5" stroke-linejoin="round"/>`;
  s += `<rect x="236" y="662" width="128" height="26" rx="13" fill="#${P.peach}" stroke="#E7B48E" stroke-width="4"/>`;
  s += `<circle cx="300" cy="675" r="17" fill="#FFFFFF" stroke="#E7B48E" stroke-width="4"/>`;
  // falling drop
  s += `<path d="M300,758 C292,772 288,780 288,788 A12,12 0 0 0 312,788 C312,780 308,772 300,758 Z" fill="#${P.sky}" stroke="#9DBDEB" stroke-width="3"/>`;
  // conical flask (faint pink = phenolphthalein end point)
  s += flask(300, 812, 955, "#FFC9D6", 0.85, 0.5);
  return svg(W, H, s);
}

// ---------- 8. closing flask with rising bubbles & hearts ----------
function closing() {
  const W = 900, H = 1000;
  let s = `<ellipse cx="450" cy="960" rx="330" ry="24" fill="#B9A9E0" fill-opacity="0.28"/>`;
  s += flask(450, 420, 950, "#D9C6F7", 1.55, 0.52);
  s += bubble(470, 345, 26) + bubble(420, 270, 18) + bubble(480, 205, 12);
  s += heart(560, 130, 34, "#FFC6D0") + heart(330, 175, 24, "#C4EBD2") + heart(620, 300, 18, "#C4DCF8");
  s += bubble(250, 360, 14) + bubble(690, 210, 16);
  return svg(W, H, s);
}

async function png(name, svgStr) {
  await sharp(Buffer.from(svgStr)).png().toFile(path.join(OUT, name));
}
async function jpg(name, svgStr) {
  await sharp(Buffer.from(svgStr)).jpeg({ quality: 90 }).toFile(path.join(OUT, name));
}

async function main() {
  await jpg("bg_title.jpg", blobBg([
    [0.06, 0.1, 0.42, "FFCAD5", 0.95], [0.5, -0.06, 0.3, "FFE2CB", 0.85], [0.98, 0.2, 0.38, "CFE2FB", 0.95],
    [0.86, 1.06, 0.44, "CCEFD9", 0.95], [0.25, 1.12, 0.38, "E4D7FB", 0.95]], titleExtras));
  await jpg("bg_close.jpg", blobBg([
    [0.95, 0.08, 0.42, "FFCAD5", 0.95], [0.45, -0.08, 0.3, "CFE2FB", 0.85], [0.02, 0.25, 0.36, "E4D7FB", 0.95],
    [0.12, 1.05, 0.42, "FFE2CB", 0.9], [0.8, 1.1, 0.42, "CCEFD9", 0.95]], titleExtras));
  await png("hero.png", hero());
  await png("corner.png", corner());
  await png("flask_acid.png", smallFlask("#FFB6C6"));
  await png("flask_base.png", smallFlask("#BCD5F8"));
  await png("flask_salt.png", smallFlask("#C4EBD2"));
  await png("flask_water.png", smallFlask("#CDEEF2"));
  await png("beaker_strong.png", particleBeaker("strong"));
  await png("beaker_weak.png", particleBeaker("weak"));
  await png("mol_h3o.png", molecule3("O", "H", "#FFC6D0", "#F4A3B4", "#FFFFFF", "#CFC5EA", 92, 58, 172, { charge: true }));
  await png("mol_bf3.png", molecule3("B", "F", "#FFD6B8", "#F2B48C", "#E3F3C4", "#C3DE9A", 80, 62, 178));
  await png("mol_alcl3.png", molecule3("Al", "Cl", "#C4DCF8", "#9DBDEB", "#C4EBD2", "#9BD3AF", 86, 68, 182));
  await png("burette.png", burette());
  await png("closing.png", closing());
  console.log("assets written to", OUT);
}
main().catch((e) => { console.error(e); process.exit(1); });
