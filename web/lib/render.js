/*
 * render.mjs — deck model + theme → pptx（主題驅動版面引擎）
 * 同構：呼叫端注入 PptxGenJS 建構子與 image() 解析器。
 *
 * renderDeck(deck, theme, {
 *    PptxGenJS,                      // 建構子（Node: import；瀏覽器: window.PptxGenJS）
 *    image(path) -> {data,w,h}|null, // 解析圖片為 { data:"image/png;base64,..", w, h }
 *    footerText, logo                // 選填：頁尾文字、封面 logo（{data,w,h}）
 * }) -> pres   （呼叫端負責輸出）
 */

const hx = h => { h = String(h).replace("#", ""); return [0, 2, 4].map(i => parseInt(h.substr(i, 2), 16)); };
const toHex = rgb => rgb.map(v => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, "0")).join("").toUpperCase();
const mix = (a, b, t) => { const A = hx(a), B = hx(b); return toHex(A.map((v, i) => v + (B[i] - v) * t)); };
const lighten = (c, t) => mix(c, "FFFFFF", t);
const darken = (c, t) => mix(c, "000000", t);
const lum = c => { const [r, g, b] = hx(c); return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255; };

function palette(theme) {
  const c = theme.colors;
  const navy = lum(c.brandDark) < 0.35 ? c.brandDark : darken(c.accent1, 0.45);
  const cyan = c.brandAccent;
  const royal = mix(cyan, navy, 0.45); // distinct mid-blue for panels / flow alternation
  const slate = darken(c.dk2, 0.2);
  return {
    navy, cyan, royal,
    orange: c.brandWarm,
    gray: lum(c.lt2) > 0.85 ? c.lt2 : "F1EEF1",
    slate,
    slateSoft: mix(slate, "FFFFFF", 0.28),
    body: "3A3A3A",
    ice: lighten(navy, 0.9),
    white: "FFFFFF",
    foot: "9AA3B2",
  };
}

export function renderDeck(deck, theme, opts) {
  const { PptxGenJS, image } = opts;
  const P = palette(theme);
  const F = { light: theme.fonts.cjk, cjk: theme.fonts.cjk, latin: theme.fonts.majorLatin };
  const W = theme.w || 13.333, H = theme.h || 7.5;
  const footerText = opts.footerText || "";

  const pres = new PptxGenJS();
  pres.defineLayout({ name: "M", width: W, height: H });
  pres.layout = "M";

  // three-dot brand motif (vector, recoloured to brand cyan)
  const dots = (s, x, y, d, gap = d * 0.45, color = P.cyan) => {
    for (let i = 0; i < 3; i++) s.addShape("ellipse", { x: x + i * (d + gap), y, w: d, h: d, fill: { color }, line: { type: "none" } });
  };
  const footer = (s, n) => {
    if (footerText) s.addText(footerText, { x: 0.5, y: H - 0.48, w: W - 1.5, h: 0.3, fontFace: F.cjk, fontSize: 9, color: P.foot });
    s.addText(String(n), { x: W - 0.9, y: H - 0.48, w: 0.5, h: 0.3, fontFace: F.cjk, fontSize: 9, color: P.foot, align: "right" });
  };
  const putImage = (s, path, box) => {
    const im = image && image(path);
    if (!im) { // missing image → placeholder frame
      s.addShape("rect", { x: box.x, y: box.y, w: box.w, h: box.h, fill: { color: P.gray }, line: { color: "CCCCCC", width: 1 } });
      s.addText("（找不到圖片）\n" + path, { x: box.x, y: box.y, w: box.w, h: box.h, align: "center", valign: "middle", fontFace: F.cjk, fontSize: 12, color: "999999" });
      return;
    }
    const sc = Math.min(box.w / im.w, box.h / im.h);
    const dw = im.w * sc, dh = im.h * sc;
    s.addImage({ data: im.data, x: box.x + (box.w - dw) / 2, y: box.y + (box.h - dh) / 2, w: dw, h: dh,
      shadow: { type: "outer", color: "8899AA", blur: 8, offset: 3, angle: 90, opacity: 0.45 } });
  };

  const B = {
    cover(m) {
      const s = pres.addSlide(); s.background = { color: P.navy };
      s.addShape("ellipse", { x: W - 4.4, y: 1.5, w: 3.5, h: 3.5, fill: { color: darken(P.royal, 0.25) }, line: { type: "none" } });
      s.addShape("ellipse", { x: W - 2.6, y: 1.4, w: 3.6, h: 3.6, fill: { color: P.royal }, line: { type: "none" } });
      s.addShape("rect", { x: 0, y: H - 0.95, w: W, h: 0.5, fill: { color: P.cyan, transparency: 78 }, line: { type: "none" } });
      if (opts.logo && opts.logo.data) { const lw = 2.6, lh = lw * opts.logo.h / opts.logo.w; s.addImage({ data: opts.logo.data, x: 0.72, y: 2.25, w: lw, h: lh }); }
      else dots(s, 0.75, 2.5, 0.42);
      s.addShape("parallelogram", { x: -0.6, y: 3.05, w: 7.0, h: 1.95, fill: { color: mix(P.royal, P.navy, 0.35), transparency: 15 }, line: { type: "none" } });
      s.addText(m.title || "", { x: 0.78, y: 3.15, w: 6.0, h: 0.9, fontFace: F.light, fontSize: 32, color: P.ice, valign: "middle" });
      if (m.subtitle) s.addText(m.subtitle, { x: 0.78, y: 4.02, w: 6.0, h: 0.7, fontFace: F.light, fontSize: 22, color: mix(P.ice, P.cyan, 0.2), valign: "middle" });
      if (m.date) s.addText("DATE " + m.date, { x: 2.4, y: 4.78, w: 3.6, h: 0.35, fontFace: F.cjk, fontSize: 13, color: P.ice, align: "right", charSpacing: 2 });
      if (m.foot) s.addText(m.foot, { x: 0.74, y: H - 1.9, w: 8, h: 0.4, fontFace: F.cjk, fontSize: 16, color: P.white });
    },
    agenda(m, n) {
      const s = pres.addSlide(); s.background = { color: P.white };
      s.addText([{ text: "目錄 ", options: { fontFace: F.cjk } }, { text: "Agenda", options: { fontFace: F.light, color: P.slateSoft } }],
        { x: 0.6, y: 0.55, w: 9, h: 0.9, fontSize: 34, color: P.slate });
      dots(s, W - 1.35, 0.72, 0.24);
      const items = m.items || [], half = Math.ceil(items.length / 2), rows = half;
      const colX = [0.9, W / 2 + 0.3], top = 2.05, rowH = Math.min(1.18, 4.7 / rows);
      items.forEach((t, i) => {
        const col = i < half ? 0 : 1, row = i < half ? i : i - half, x = colX[col], y = top + row * rowH;
        s.addShape("ellipse", { x, y, w: 0.6, h: 0.6, fill: { color: P.cyan }, line: { type: "none" } });
        s.addText(String(i + 1), { x, y, w: 0.6, h: 0.6, align: "center", valign: "middle", fontFace: F.cjk, fontSize: 19, bold: true, color: P.white });
        s.addText(t, { x: x + 0.82, y: y - 0.05, w: (W / 2 - 1.5), h: 0.7, valign: "middle", fontFace: F.cjk, fontSize: 16, color: P.body });
      });
      footer(s, n);
    },
    section(m, n) {
      const s = pres.addSlide(); s.background = { color: P.gray };
      s.addShape("rect", { x: 1.35, y: 1.3, w: 0.30, h: 3.1, fill: { color: P.orange, transparency: 15 }, line: { type: "none" }, rotate: 18 });
      s.addShape("rect", { x: 0.55, y: -1.2, w: 0.72, h: H + 3, fill: { color: P.cyan }, line: { type: "none" }, rotate: 18 });
      dots(s, 2.65, 2.2, 0.34);
      if (m.num) s.addText("第 " + m.num + " 章", { x: 2.95, y: 2.55, w: 6, h: 0.4, fontFace: F.cjk, fontSize: 15, color: P.cyan, charSpacing: 3 });
      s.addText(m.title || "", { x: 2.9, y: 2.95, w: W - 3.4, h: 1.0, fontFace: F.light, fontSize: 40, color: P.slate });
      s.addShape("line", { x: 3.0, y: 4.05, w: 3.0, h: 0, line: { color: P.slate, width: 2.5 } });
      if (m.subtitle) s.addText(m.subtitle, { x: 3.0, y: 4.18, w: 8, h: 0.5, fontFace: F.light, fontSize: 18, color: P.slateSoft });
      footer(s, n);
    },
    content(m, n) {
      const s = pres.addSlide(); s.background = { color: P.white };
      s.addText(m.title || "", { x: 0.6, y: 0.5, w: W - 2.3, h: 0.9, fontFace: F.cjk, fontSize: 26, color: P.slate, valign: "middle" });
      dots(s, W - 1.28, 0.66, 0.22);
      const hasImg = !!m.img;
      const bulletW = hasImg ? 4.35 : (W - 1.3);
      if (m.bullets && m.bullets.length) {
        const items = m.bullets.map((b, i) => ({ text: b, options: { bullet: { indent: 16 }, fontFace: F.cjk, fontSize: 14.5, color: P.body, paraSpaceAfter: 9, breakLine: i !== m.bullets.length - 1 } }));
        s.addText(items, { x: 0.62, y: 1.85, w: bulletW, h: H - 2.7, valign: "top", lineSpacingMultiple: 1.05 });
      }
      if (hasImg) putImage(s, m.img, { x: 5.3, y: 1.7, w: W - 5.8, h: H - 2.25 });
      else if (!m.bullets || !m.bullets.length) dots(s, W / 2 - 1.0, H / 2 - 0.3, 0.6, 0.5, mix(P.cyan, "FFFFFF", 0.15));
      footer(s, n);
    },
    flow(m, n) {
      const s = pres.addSlide(); s.background = { color: P.white };
      s.addText(m.title || "流程", { x: 0.6, y: 0.5, w: W - 2.3, h: 0.9, fontFace: F.cjk, fontSize: 26, color: P.slate, valign: "middle" });
      dots(s, W - 1.28, 0.66, 0.22);
      const steps = m.steps || [], k = steps.length || 1, bw = Math.min(2.6, (W - 1.5 - (k - 1) * 0.62) / k), gap = 0.62;
      const total = k * bw + (k - 1) * gap; let x = (W - total) / 2; const y = H / 2 - 0.7;
      steps.forEach((st, i) => {
        s.addShape("roundRect", { x, y, w: bw, h: 1.35, rectRadius: 0.12, fill: { color: i % 2 ? P.royal : P.cyan }, line: { type: "none" },
          shadow: { type: "outer", color: "9AA8C0", blur: 6, offset: 3, angle: 90, opacity: 0.4 } });
        s.addText([{ text: "STEP " + (i + 1) + "\n", options: { fontSize: 11, color: "EAF3FF", charSpacing: 2 } }, { text: st, options: { fontSize: 18, bold: true, color: P.white, fontFace: F.cjk } }],
          { x, y, w: bw, h: 1.35, align: "center", valign: "middle" });
        if (i < k - 1) s.addText("▶", { x: x + bw, y, w: gap, h: 1.35, align: "center", valign: "middle", fontSize: 16, color: P.royal });
        x += bw + gap;
      });
      if (m.note) s.addText(m.note, { x: 0.6, y: y + 1.9, w: W - 1.2, h: 0.5, align: "center", fontFace: F.cjk, fontSize: 15, color: P.slateSoft });
      footer(s, n);
    },
    closing(m, n) {
      const s = pres.addSlide(); s.background = { color: P.white };
      dots(s, 0.55, 0.5, 0.34);
      s.addText([{ text: "Thank you for your\n" }, { text: "Attention" }],
        { x: 1, y: 2.4, w: W - 2, h: 2.4, align: "center", valign: "middle", fontFace: F.latin, fontSize: 40, bold: true, color: P.navy, lineSpacingMultiple: 1.4 });
      if (m.subtitle) s.addText(m.subtitle, { x: 1, y: 4.85, w: W - 2, h: 0.5, align: "center", fontFace: F.cjk, fontSize: 16, color: P.slateSoft });
      if (m.foot) s.addText(m.foot, { x: 0.5, y: H - 0.48, w: 6, h: 0.3, fontFace: F.cjk, fontSize: 10, color: P.foot });
      s.addText(String(n), { x: W - 0.9, y: H - 0.48, w: 0.5, h: 0.3, fontFace: F.cjk, fontSize: 10, color: P.foot, align: "right" });
    },
  };

  let n = 0;
  for (const m of deck) { n++; (B[m.t] || (() => {}))(m, n); }
  return pres;
}

export default renderDeck;
