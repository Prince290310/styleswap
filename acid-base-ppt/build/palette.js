// "pH pastel" palette: every hue is a soft version of a universal-indicator colour.
// fill = pastel, T = very light tint for card backgrounds, D = deep shade for text/icons (>= 4.5:1 on white).
const P = {
  ink: "2E2A4F", inkSoft: "57527A", muted: "6F6A8E", bg: "FBF9FE", white: "FFFFFF", line: "E6E0F3", shadow: "8C7FB8",
  glass: "B7AAD9",

  rose: "FFC6D0", roseT: "FFEEF2", roseD: "B5375F",
  peach: "FFD6B8", peachT: "FFF2E8", peachD: "A9531D",
  butter: "FFE9A6", butterT: "FFF8DE", butterD: "7D6000",
  mint: "C4EBD2", mintT: "EAF8EF", mintD: "21744A",
  aqua: "BDE7EA", aquaT: "E9F7F8", aquaD: "167178",
  sky: "C4DCF8", skyT: "EAF2FD", skyD: "2C63A8",
  lav: "DCCDF7", lavT: "F3EEFD", lavD: "6A40B3",
};

// pH 0 -> 14, pastel universal indicator
P.ph = ["F4A3B4", "F9B1BC", "FDBFB6", "FFCDB0", "FFDCA8", "FFEAA8", "EEF0A9", "CDEBC0",
  "B9E6CF", "B3E1E2", "B8D6F2", "C2CCF4", "CCC3F3", "D8BFEF", "E3BCE9"];

// six speakers walk along the pH scale: 1 = acidic rose ... 6 = basic lavender
P.speaker = [
  { fill: P.rose, tint: P.roseT, deep: P.roseD },
  { fill: P.peach, tint: P.peachT, deep: P.peachD },
  { fill: P.butter, tint: P.butterT, deep: P.butterD },
  { fill: P.mint, tint: P.mintT, deep: P.mintD },
  { fill: P.sky, tint: P.skyT, deep: P.skyD },
  { fill: P.lav, tint: P.lavT, deep: P.lavD },
];

module.exports = { P };
