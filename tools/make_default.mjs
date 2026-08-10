/*
 * make_default.mjs — 產生「中性、無品牌」的內建原型範本 → web/templates/Default.pptx
 * 4 頁：封面 / 章節 / 內容 / 結尾，帶 {{標記}}，供 Mode B 克隆。
 */
import PptxGenJS from "pptxgenjs";
import path from "path";
import { fileURLToPath } from "url";

const __dir = path.dirname(fileURLToPath(import.meta.url));
const OUT = path.resolve(__dir, "../web/templates/Default.pptx");

const C = { ink: "222B36", accent: "4E79A7", accentSoft: "AFC1D6", gray: "F1F3F5", slate: "2E3A46", body: "3A3A3A", muted: "8A97A5", white: "FFFFFF", frameFill: "EEF1F4", frameLine: "CBD5E0" };
const F = { cjk: "Microsoft JhengHei", latin: "Calibri Light" };

const p = new PptxGenJS();
p.defineLayout({ name: "W", width: 13.333, height: 7.5 });
p.layout = "W";

// 1) cover
let s = p.addSlide(); s.background = { color: C.ink };
s.addShape("rect", { x: 9.0, y: 0, w: 4.333, h: 7.5, fill: { color: C.accent, transparency: 86 }, line: { type: "none" } });
s.addShape("rect", { x: 0.78, y: 3.98, w: 1.25, h: 0.06, fill: { color: C.accent }, line: { type: "none" } });
s.addText("{{TITLE}}", { x: 0.78, y: 2.55, w: 9.5, h: 1.1, fontFace: F.cjk, fontSize: 34, bold: true, color: C.white, valign: "middle" });
s.addText("{{SUBTITLE}}", { x: 0.8, y: 3.5, w: 9, h: 0.6, fontFace: F.cjk, fontSize: 18, color: C.accentSoft, valign: "middle" });
s.addText("{{DATE}}", { x: 0.8, y: 4.2, w: 6, h: 0.4, fontFace: F.cjk, fontSize: 13, color: C.muted });
s.addText("{{PRESENTER}}", { x: 0.8, y: 6.45, w: 8, h: 0.4, fontFace: F.cjk, fontSize: 14, color: C.accentSoft });

// 2) section
s = p.addSlide(); s.background = { color: C.gray };
s.addShape("rect", { x: 0.78, y: 2.78, w: 0.30, h: 0.30, fill: { color: C.accent }, line: { type: "none" } });
s.addText("{{SECTION}}", { x: 1.25, y: 2.6, w: 11, h: 1.05, fontFace: F.cjk, fontSize: 40, bold: true, color: C.slate, valign: "middle" });
s.addShape("rect", { x: 1.27, y: 3.72, w: 2.4, h: 0.05, fill: { color: C.accent }, line: { type: "none" } });
s.addText("{{SECTION_SUB}}", { x: 1.27, y: 3.9, w: 10, h: 0.6, fontFace: F.cjk, fontSize: 18, color: C.muted });

// 3) content
s = p.addSlide(); s.background = { color: C.white };
s.addText("{{TITLE}}", { x: 0.6, y: 0.5, w: 12, h: 0.9, fontFace: F.cjk, fontSize: 26, bold: true, color: C.slate, valign: "middle" });
s.addShape("rect", { x: 0.63, y: 1.34, w: 1.0, h: 0.045, fill: { color: C.accent }, line: { type: "none" } });
s.addText([{ text: "{{BULLETS}}", options: { bullet: { indent: 16 } } }], { x: 0.62, y: 1.85, w: 4.5, h: 4.9, fontFace: F.cjk, fontSize: 15, color: C.body, valign: "top", paraSpaceAfter: 9 });
s.addText("{{IMAGE}}", { x: 5.4, y: 1.7, w: 7.3, h: 5.2, fill: { color: C.frameFill }, line: { color: C.frameLine, width: 1 }, align: "center", valign: "middle", fontFace: F.cjk, fontSize: 14, color: C.muted });

// 4) closing (no markers)
s = p.addSlide(); s.background = { color: C.ink };
s.addText("Thank you", { x: 1, y: 3.0, w: 11.333, h: 1.2, align: "center", valign: "middle", fontFace: F.latin, fontSize: 44, bold: true, color: C.white });
s.addShape("rect", { x: 6.17, y: 4.35, w: 1.0, h: 0.05, fill: { color: C.accent }, line: { type: "none" } });

await p.writeFile({ fileName: OUT });
console.log("wrote", OUT);
