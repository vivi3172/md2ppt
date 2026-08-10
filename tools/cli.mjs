/*
 * cli.mjs — Node 產生器（開發/驗證用）
 * 用法: node tools/cli.mjs <內容資料夾> <範本.pptx> <輸出.pptx>
 *   範本含 {{標記}} → Mode B（克隆原型）；否則 → Mode A（主題版面）。
 */
import fs from "fs";
import path from "path";
import PptxGenJS from "pptxgenjs";
import JSZip from "jszip";
import { parseMarkdown } from "../src/parseMd.mjs";
import { deriveTheme } from "../src/theme.mjs";
import { renderDeck } from "../src/render.mjs";
import { buildFromTemplate } from "../src/fromTemplate.mjs";

function imgSize(buf) {
  if (buf.length > 24 && buf[0] === 0x89 && buf[1] === 0x50) return { w: buf.readUInt32BE(16), h: buf.readUInt32BE(20) };
  if (buf[0] === 0xff && buf[1] === 0xd8) { let o = 2; while (o < buf.length) { if (buf[o] !== 0xff) { o++; continue; } const mk = buf[o + 1]; if (mk >= 0xc0 && mk <= 0xcf && mk !== 0xc4 && mk !== 0xc8 && mk !== 0xcc) return { h: buf.readUInt16BE(o + 5), w: buf.readUInt16BE(o + 7) }; o += 2 + buf.readUInt16BE(o + 2); } }
  return { w: 1600, h: 900 };
}
const extOf = p => (/\.jpe?g$/i.test(p) ? "jpeg" : /\.gif$/i.test(p) ? "gif" : "png");
const mimeOf = p => "image/" + extOf(p);

async function hasMarkers(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  for (const n of Object.keys(zip.files)) {
    if (/^ppt\/slides\/slide\d+\.xml$/.test(n)) { if (/\{\{[A-Z_]+\}\}/.test(await zip.file(n).async("string"))) return true; }
  }
  return false;
}

async function main() {
  const [folder, template, out] = process.argv.slice(2);
  if (!folder || !template || !out) { console.error("用法: node tools/cli.mjs <內容資料夾> <範本.pptx> <輸出.pptx>"); process.exit(1); }
  const mdFile = fs.readdirSync(folder).find(f => /\.md$/i.test(f));
  if (!mdFile) throw new Error("資料夾內找不到 .md");
  const md = fs.readFileSync(path.join(folder, mdFile), "utf8");
  const { deck, warnings } = parseMarkdown(md, { fallbackTitle: path.basename(mdFile, ".md") });

  const image = (rel) => {
    const cands = [path.join(folder, rel), path.join(folder, "images", path.basename(rel)), path.resolve(rel)];
    const fp = cands.find(p => fs.existsSync(p));
    if (!fp) return null;
    const buf = fs.readFileSync(fp); const { w, h } = imgSize(buf);
    return { data: mimeOf(fp) + ";base64," + buf.toString("base64"), bytes: new Uint8Array(buf), ext: extOf(fp), w, h };
  };

  const tplBytes = fs.readFileSync(template);
  fs.mkdirSync(path.dirname(out), { recursive: true });
  let mode;
  if (await hasMarkers(tplBytes)) {
    mode = "B (原型克隆)";
    const bytes = await buildFromTemplate(new Uint8Array(tplBytes), deck, { JSZip, image });
    fs.writeFileSync(out, Buffer.from(bytes));
  } else {
    mode = "A (主題版面)";
    const theme = await deriveTheme(tplBytes, JSZip);
    const pres = renderDeck(deck, theme, { PptxGenJS, image, footerText: path.basename(mdFile, ".md") });
    await pres.writeFile({ fileName: out });
  }
  console.log(`✔ 產出 ${out}｜${deck.length} 張｜Mode ${mode}`);
  if (warnings.length) { console.log(`⚠ ${warnings.length} 提醒`); warnings.forEach(w => console.log("  - " + w)); }
}
main().catch(e => { console.error(e); process.exit(1); });
