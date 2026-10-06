// Shared post-processing for pptxgenjs output.
// pptxgenjs 4.0.1 writes an <a:pPr> before *every* run of a multi-run paragraph.
// The schema allows one, as the paragraph's first child, so keep the first and drop the rest.
const fs = require("fs");
const JSZip = require("jszip");

const PPR_RE = /<a:pPr\b[^>]*\/>|<a:pPr\b[^>]*>[\s\S]*?<\/a:pPr>/g;

function dedupeParagraphProps(xml) {
  return xml.replace(/<a:p>([\s\S]*?)<\/a:p>/g, (whole, inner) => {
    let seen = false;
    const fixed = inner.replace(PPR_RE, (m, offset) => {
      if (!seen && offset === 0) { seen = true; return m; }
      return "";
    });
    return "<a:p>" + fixed + "</a:p>";
  });
}

// pptxgenjs writes the theme fonts but hard-codes Office's colour scheme; write ours (and a name).
const SLOTS = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
function themeColors(xml, theme) {
  for (const k of SLOTS) if (!/^[0-9A-F]{6}$/i.test(theme.colors[k] || "")) throw new Error(`theme colour ${k} must be 6 hex digits`);
  const name = theme.name.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");
  const scheme = `<a:clrScheme name="${name}">` + SLOTS.map((k) => `<a:${k}><a:srgbClr val="${theme.colors[k].toUpperCase()}"/></a:${k}>`).join("") + "</a:clrScheme>";
  return xml.replace(/<a:clrScheme\b[\s\S]*?<\/a:clrScheme>/, () => scheme)
    .replace(/(<a:(?:theme|fontScheme)\b[^>]*?\bname=")[^"]*"/g, (_, head) => `${head}${name}"`);
}

async function postprocess(file, theme) {
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const parts = Object.keys(zip.files).filter((n) =>
    /^ppt\/(slides|slideLayouts|slideMasters|notesSlides)\/[^/]+\.xml$/.test(n));
  for (const name of parts) {
    const xml = await zip.file(name).async("string");
    const out = dedupeParagraphProps(xml);
    if (out !== xml) zip.file(name, out);
  }
  if (theme) {
    const part = "ppt/theme/theme1.xml";
    zip.file(part, themeColors(await zip.file(part).async("string"), theme));
  }
  for (const name of Object.keys(zip.files)) {
    if (!name.endsWith(".xml")) continue;
    const bad = (await zip.file(name).async("string")).match(/<a:srgbClr val="((?![0-9A-Fa-f]{6}")[^"]*)"/);
    if (bad) throw new Error(`${name}: <a:srgbClr val="${bad[1]}"> is not a 6-digit hex colour`);
  }
  const buf = await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
  fs.writeFileSync(file, buf);
}

module.exports = { postprocess, dedupeParagraphProps };
