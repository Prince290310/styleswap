// Step 1: faithful, editable PPTX conversion of the original PDF (same text, same look).
const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");
const { postprocess } = require("./postprocess");

const OUT = process.argv[2] || path.join(__dirname, "out", "Acid_Base_Concepts_Original_Converted.pptx");
fs.mkdirSync(path.dirname(OUT), { recursive: true });

const BG = "F8FAFC", BAR = "4678A0", TITLE = "1F3756", BODY = "232323";

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5 in, same page size as the PDF
pres.title = "Acid–Base Concepts";
pres.subject = "F.Y. B.Sc. – Semester II | Inorganic Chemistry";
pres.theme = { headFontFace: "Arial", bodyFontFace: "Arial" };

const bar = (h) => ({ rect: { x: 0, y: 0, w: 13.333, h, fill: { color: BAR }, line: { color: BAR, width: 0 },
  shadow: { type: "outer", color: "000000", opacity: 0.3, blur: 4, offset: 2, angle: 90 } } });

pres.defineSlideMaster({
  title: "ORIGINAL_TITLE",
  background: { color: BG },
  objects: [
    bar(0.22),
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 1.5, w: 12.13, h: 0.9, align: "center", valign: "middle",
      fontSize: 38, bold: true, color: TITLE, margin: 0 }, text: "" } },
    { placeholder: { options: { name: "subtitle", type: "body", x: 0.6, y: 2.98, w: 12.13, h: 0.6, align: "center", valign: "middle",
      fontSize: 22, color: BAR, margin: 0 }, text: "" } },
    { placeholder: { options: { name: "course", type: "body", x: 0.6, y: 4.08, w: 12.13, h: 0.5, align: "center", valign: "middle",
      fontSize: 18, color: BODY, margin: 0 }, text: "" } },
  ],
});

pres.defineSlideMaster({
  title: "ORIGINAL_CONTENT",
  background: { color: BG },
  objects: [
    bar(0.18),
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.44, w: 12.13, h: 0.62, align: "center", valign: "middle",
      fontSize: 26, bold: true, color: TITLE, margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.95, y: 1.6, w: 11.55, h: 4.9, valign: "top",
      fontSize: 19, color: BODY, margin: 0, paraSpaceAfter: 10 }, text: "" } },
    { placeholder: { options: { name: "speaker", type: "body", x: 5.6, y: 6.77, w: 2.0, h: 0.3, align: "center", valign: "middle",
      fontSize: 12, bold: true, color: BAR, margin: 0 }, text: "" } },
  ],
});

const S = [
  ["1. What are Acids and Bases?", 1, [
    "Acid–base concepts help us understand how substances behave in chemical reactions.",
    "In simple words: an acid can give H⁺, while a base can accept H⁺ or provide OH⁻ depending on the concept.",
    "We will study four main ideas: Arrhenius, Brønsted–Lowry, Solvent System and Lewis.",
    "These concepts become broader as we move from one theory to another."]],
  ["2. Arrhenius Concept – Basic Idea", 1, [
    "According to Arrhenius, an acid produces H⁺ ions when dissolved in water.",
    "A base produces OH⁻ ions when dissolved in water.",
    "Acid:  HA → H⁺ + A⁻",
    "Base:  BOH → B⁺ + OH⁻",
    "In water, H⁺ is also represented as H₃O⁺."]],
  ["3. Arrhenius Acids and Bases – Examples", 1, [
    "Acids: HCl → H⁺ + Cl⁻",
    "H₂SO₄ → 2H⁺ + SO₄²⁻",
    "CH₃COOH → H⁺ + CH₃COO⁻",
    "Bases: NaOH → Na⁺ + OH⁻",
    "KOH → K⁺ + OH⁻",
    "Ca(OH)₂ → Ca²⁺ + 2OH⁻"]],
  ["4. Strong and Weak Acids/Bases", 2, [
    "The notes relate strength to how much the substance dissociates into ions.",
    "Complete or very extensive dissociation → strong acid/base.",
    "Partial dissociation → weak acid/base.",
    "For acids: Ka = [H⁺][A⁻] / [HA]",
    "For bases: Kb = [B⁺][OH⁻] / [BOH]",
    "The larger the dissociation tendency, the stronger the electrolyte."]],
  ["5. Neutralization and Arrhenius Applications", 2, [
    "Acid + Base → Salt + Water",
    "Example: HCl + NaOH → NaCl + H₂O",
    "The notes also show that non-metal oxides can form acidic substances.",
    "Metal oxides can form basic substances.",
    "Arrhenius concept is therefore useful for many reactions occurring in water."]],
  ["6. Limitations of Arrhenius Concept", 2, [
    "It mainly applies to aqueous (water) solutions.",
    "Substances insoluble in water cannot be easily classified using this concept.",
    "Substances that do not generate H⁺ or OH⁻ cannot be classified as acids or bases by this definition.",
    "This leads us to a broader concept: Brønsted–Lowry."]],
  ["7. Brønsted–Lowry Concept", 3, [
    "A Brønsted–Lowry acid is a proton (H⁺) donor.",
    "A Brønsted–Lowry base is a proton (H⁺) acceptor.",
    "Example: HCl → H⁺ + Cl⁻",
    "HCl donates H⁺, so HCl acts as an acid.",
    "Cl⁻ can accept H⁺, so it can act as a base."]],
  ["8. Conjugate Acid–Base Pairs", 3, [
    "When an acid donates H⁺, it forms its conjugate base.",
    "When a base accepts H⁺, it forms its conjugate acid.",
    "Example: H₂SO₄ + H₂O ⇌ H₃O⁺ + HSO₄⁻",
    "H₂SO₄ / HSO₄⁻ form one conjugate pair.",
    "H₂O / H₃O⁺ form the other conjugate pair."]],
  ["9. Brønsted–Lowry Examples", 3, [
    "CH₃COOH + H₂O ⇌ H₃O⁺ + CH₃COO⁻",
    "NH₄⁺ + H₂O ⇌ H₃O⁺ + NH₃",
    "H₂O + NH₃ ⇌ NH₄⁺ + OH⁻",
    "The same substance can behave as an acid or a base depending on the reaction.",
    "This makes the concept broader than Arrhenius."]],
  ["10. Brønsted–Lowry Limitations", 4, [
    "It depends on transfer of a proton (H⁺).",
    "Reactions that do not involve proton transfer are not explained well.",
    "Some acid–base behavior in non-protonic solvents is not explained.",
    "Examples such as BF₃ and AlCl₃ require a still broader concept.",
    "That broader concept is the Lewis concept."]],
  ["11. Solvent System Concept", 4, [
    "This concept considers the solvent in which the substance is dissolved.",
    "When a solvent undergoes self-ionization, it produces a cation and an anion.",
    "In water: H₂O + H₂O ⇌ H₃O⁺ + OH⁻",
    "A substance increasing the cation character of the solvent acts as an acid.",
    "A substance increasing the anion character acts as a base."]],
  ["12. Solvent System – Examples", 4, [
    "In water: HCl gives H⁺/H₃O⁺, so it behaves as an acid.",
    "NaOH gives OH⁻, so it behaves as a base.",
    "In liquid ammonia: NH₃ + NH₃ ⇌ NH₄⁺ + NH₂⁻",
    "NH₄Cl acts as an acid in ammonia, while KNH₂ acts as a base.",
    "So, the same substance can behave differently in different solvents."]],
  ["13. Lewis Concept", 5, [
    "Lewis acid: a substance that accepts an electron pair.",
    "Lewis base: a substance that donates an electron pair.",
    "Example: Ag⁺ + 2NH₃ → [Ag(NH₃)₂]⁺",
    "NH₃ donates an electron pair, so it is the Lewis base.",
    "Ag⁺ accepts the electron pair, so it is the Lewis acid."]],
  ["14. Common Lewis Acids and Bases", 5, [
    "Lewis acids include simple cations such as Ag⁺ and Cu²⁺.",
    "Compounds such as BF₃ and AlCl₃ can act as Lewis acids because they can accept an electron pair.",
    "Lewis bases include anions such as OH⁻ and halide ions.",
    "Molecules with lone pairs, such as NH₃ and H₂O, can act as Lewis bases.",
    "The Lewis concept explains many coordination-compound reactions."]],
  ["15. Advantages and Limitation of Lewis Concept", 5, [
    "It explains acid–base reactions that do not involve proton transfer.",
    "It helps explain coordination compound formation.",
    "It explains acid–base properties of many metallic and non-metallic compounds.",
    "However, the concept does not easily explain the relative strength of acids and bases.",
    "Overall, it is a very broad acid–base concept."]],
  ["16. Acid–Base Titration", 6, [
    "Acid–base titration is also called neutralization titration.",
    "It is used to study or determine the amount/concentration of an acid or base.",
    "Examples from the notes: HCl vs NaOH and CH₃COOH vs NaOH.",
    "Methods mentioned include classical titration, pH-metry, potentiometry and conductometry.",
    "A titration curve shows how pH changes as one solution is added to another."]],
  ["17. Strong Acid–Strong Base Titration", 6, [
    "Example used in the notes: 10 mL of 0.1 M HCl titrated with 0.1 M NaOH.",
    "HCl and NaOH are treated as strong acid and strong base, so they dissociate completely.",
    "Before neutralization, the solution is acidic and pH is below 7.",
    "At the neutralization point, equal amounts react and pH = 7.",
    "After the equivalence point, excess NaOH makes the solution basic and pH rises above 7."]],
  ["18. Quick Recap", 6, [
    "Arrhenius: acid gives H⁺ in water; base gives OH⁻ in water.",
    "Brønsted–Lowry: acid donates H⁺; base accepts H⁺.",
    "Solvent System: acid/base behavior depends on the solvent and its ions.",
    "Lewis: acid accepts an electron pair; base donates an electron pair.",
    "All four concepts help us understand acid–base behavior from increasingly broader viewpoints."]],
];

const paras = (lines) => lines.map((t, i) => ({ text: t, options: { breakLine: i < lines.length - 1 } }));

// Title slide
let s = pres.addSlide({ masterName: "ORIGINAL_TITLE" });
s.addText("ACID–BASE CONCEPTS", { placeholder: "title" });
s.addText("A simple and understandable presentation", { placeholder: "subtitle" });
s.addText("F.Y. B.Sc. – Semester II | Inorganic Chemistry", { placeholder: "course" });

for (const [title, speaker, lines] of S) {
  s = pres.addSlide({ masterName: "ORIGINAL_CONTENT" });
  s.addText(title, { placeholder: "title" });
  s.addText(paras(lines), { placeholder: "body" });
  s.addText(`Speaker ${speaker}`, { placeholder: "speaker" });
}

// Thank-you slide (subtitle under the title, then the two lines)
s = pres.addSlide({ masterName: "ORIGINAL_CONTENT" });
s.addText("19. Thank You", { placeholder: "title" });
s.addText("Acid–Base Concepts | F.Y. B.Sc. Inorganic Chemistry", { x: 0.6, y: 1.25, w: 12.13, h: 0.42, align: "center",
  fontSize: 17, color: BAR, margin: 0, isTextBox: true });
s.addText(paras(["Thank you!", "Any questions?"]), { x: 0.95, y: 2.05, w: 11.55, h: 1.2, valign: "top",
  fontSize: 19, color: BODY, margin: 0, paraSpaceAfter: 12, isTextBox: true });

pres.writeFile({ fileName: OUT }).then(async (f) => { await postprocess(f); console.log("wrote", f); });
