/*
 * fromTemplate.mjs — Mode B：原型克隆引擎
 * 直接克隆「已標記原型範本」的實際投影片（保留背景/裝飾/母片/佈景/字型 100%），
 * 只填入內容（標題/章節/條列/截圖）。同構：JSZip 以參數注入。
 *
 * buildFromTemplate(protoBytes, deck, { JSZip, image }) -> Promise<Uint8Array|Blob>
 *   image(path) -> { bytes:Uint8Array, ext:"png"|"jpeg"|..., w, h } | null
 *
 * 原型標記：
 *   封面 {{TITLE}}{{SUBTITLE}}{{DATE}}{{PRESENTER}}
 *   章節 {{SECTION}}{{SECTION_SUB}}
 *   內容 {{TITLE}} + 一段 {{BULLETS}}（自動複製成多條）+ {{IMAGE}} 截圖框
 *   結尾 無標記
 */

const EMU = 914400;
const esc = s => String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const base = p => p.split("/").pop();

function detectRole(xml) {
  if (/\{\{SECTION\}\}/.test(xml)) return "section";
  if (/\{\{BULLETS\}\}|\{\{IMAGE\}\}/.test(xml)) return "content";
  if (/\{\{DATE\}\}|\{\{PRESENTER\}\}|\{\{SUBTITLE\}\}/.test(xml)) return "cover";
  if (/\{\{TITLE\}\}/.test(xml)) return "content";
  return "closing";
}

// clone the {{BULLETS}} paragraph once per bullet (keeps its formatting)
function fillBullets(xml, bullets) {
  const re = /<a:p>(?:(?!<\/?a:p>)[\s\S])*?\{\{BULLETS\}\}(?:(?!<\/?a:p>)[\s\S])*?<\/a:p>/;
  const m = xml.match(re);
  if (!m) return xml;
  const tpl = m[0];
  if (!bullets || !bullets.length) {
    return xml.replace(tpl, '<a:p><a:pPr><a:buNone/></a:pPr><a:endParaRPr/></a:p>');
  }
  const paras = bullets.map(b => tpl.replace("{{BULLETS}}", esc(b))).join("");
  return xml.replace(tpl, paras);
}

// replace the {{IMAGE}} frame shape with a fitted <p:pic>, or remove it
function fillImage(xml, img, relId, picId) {
  const re = /<p:sp>(?:(?!<\/?p:sp>)[\s\S])*?\{\{IMAGE\}\}(?:(?!<\/?p:sp>)[\s\S])*?<\/p:sp>/;
  const m = xml.match(re);
  if (!m) return { xml, used: false };
  if (!img) return { xml: xml.replace(m[0], ""), used: false };
  const off = m[0].match(/<a:off x="(-?\d+)" y="(-?\d+)"\/>/);
  const ext = m[0].match(/<a:ext cx="(\d+)" cy="(\d+)"\/>/);
  const X = +off[1], Y = +off[2], CX = +ext[1], CY = +ext[2];
  const ia = img.w / img.h, ba = CX / CY;
  let fcx, fcy;
  if (ia > ba) { fcx = CX; fcy = Math.round(CX / ia); } else { fcy = CY; fcx = Math.round(CY * ia); }
  const fx = X + Math.round((CX - fcx) / 2), fy = Y + Math.round((CY - fcy) / 2);
  const pic = `<p:pic><p:nvPicPr><p:cNvPr id="${picId}" name="screenshot"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
    `<p:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    `<p:spPr><a:xfrm><a:off x="${fx}" y="${fy}"/><a:ext cx="${fcx}" cy="${fcy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
  return { xml: xml.replace(m[0], pic), used: true };
}

function fillTokens(xml, map) {
  for (const [k, v] of Object.entries(map)) xml = xml.split("{{" + k + "}}").join(esc(v));
  return xml;
}

export async function buildFromTemplate(protoBytes, deck, opts) {
  const { JSZip, image } = opts;
  const zip = await JSZip.loadAsync(protoBytes);
  const read = async p => { const f = zip.file(p); return f ? await f.async("string") : ""; };

  // donor slides in presentation order
  const presRels = await read("ppt/_rels/presentation.xml.rels");
  const relMap = {};
  for (const m of presRels.matchAll(/Id="(rId\d+)"[^>]*Target="(slides\/slide\d+\.xml)"/g)) relMap[m[1]] = "ppt/" + m[2];
  const pres = await read("ppt/presentation.xml");
  const order = [...pres.matchAll(/<p:sldId[^>]*r:id="(rId\d+)"/g)].map(m => m[1]);
  const donorPaths = order.map(r => relMap[r]).filter(Boolean);

  const donors = {};
  for (const p of donorPaths) {
    const xml = await read(p);
    const role = detectRole(xml);
    const relsP = "ppt/slides/_rels/" + base(p) + ".rels";
    if (!donors[role]) donors[role] = { xml, rels: (await read(relsP)) || '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>' };
  }
  if (!donors.cover) throw new Error("原型範本缺少封面頁（{{TITLE}} 等標記）");
  if (!donors.content) throw new Error("原型範本缺少內容頁（{{BULLETS}}/{{IMAGE}} 標記）");
  const donorFor = t => ({ cover: donors.cover, agenda: donors.content, section: donors.section || donors.content, content: donors.content, flow: donors.content, closing: donors.closing || donors.cover }[t] || donors.content);

  // strip a notesSlide relationship (we don't clone notes)
  const stripNotes = rels => rels.replace(/<Relationship[^>]*Type="[^"]*notesSlide"[^>]*\/>/g, "");
  const cleanRels = rels => rels.replace(/<Relationship[^>]*Target="\.\.\/slides\/slide\d+\.xml"[^>]*\/>/g, ""); // (none expected)

  // build output slides
  const outSlides = [];   // { xml, rels, media:[{name,bytes}] }
  let mediaSeq = 0;
  deck.forEach((m) => {
    const d = donorFor(m.t);
    let xml = d.xml;
    let rels = stripNotes(cleanRels(d.rels));
    const media = [];

    if (m.t === "cover") xml = fillTokens(xml, { TITLE: m.title, SUBTITLE: m.subtitle, DATE: m.date, PRESENTER: m.foot });
    else if (m.t === "section") xml = fillTokens(xml, { SECTION: m.title, SECTION_SUB: m.subtitle || "" });
    else if (m.t === "closing") xml = xml; // no markers
    else { // content / agenda / flow → content donor
      const title = m.t === "agenda" ? "目錄 Agenda" : (m.title || "");
      const bullets = m.t === "agenda" ? (m.items || []).map((s, i) => (i + 1) + ". " + s)
        : m.t === "flow" ? (m.steps || []) : (m.bullets || []);
      xml = fillTokens(xml, { TITLE: title });
      xml = fillBullets(xml, bullets);
      const img = (m.t === "content" && m.img) ? image(m.img) : null;
      if (img) {
        mediaSeq++;
        const name = "shot" + mediaSeq + "." + (img.ext || "png");
        media.push({ name, bytes: img.bytes });
        const relId = "rIdimg" + mediaSeq;
        rels = rels.replace(/<\/Relationships>/, `<Relationship Id="${relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${name}"/></Relationships>`);
        xml = fillImage(xml, img, relId, 900 + mediaSeq).xml;
      } else {
        xml = fillImage(xml, null).xml;
      }
    }
    outSlides.push({ xml, rels, media });
  });

  // ---- write package ----
  // remove original slide parts + their rels
  for (const p of donorPaths) { zip.remove(p); zip.remove("ppt/slides/_rels/" + base(p) + ".rels"); }
  // remove notes slides (orphan)
  Object.keys(zip.files).filter(n => /^ppt\/notesSlides\//.test(n)).forEach(n => zip.remove(n));

  outSlides.forEach((s, i) => {
    const k = i + 1;
    zip.file(`ppt/slides/slide${k}.xml`, s.xml);
    zip.file(`ppt/slides/_rels/slide${k}.xml.rels`, s.rels);
    s.media.forEach(md => zip.file("ppt/media/" + md.name, md.bytes));
  });

  // [Content_Types].xml : ensure image defaults + slide overrides
  let ct = await read("[Content_Types].xml");
  const ensureDefault = (ext, type) => { if (!new RegExp(`Extension="${ext}"`, "i").test(ct)) ct = ct.replace(/<\/Types>/, `<Default Extension="${ext}" ContentType="${type}"/></Types>`); };
  ensureDefault("png", "image/png"); ensureDefault("jpeg", "image/jpeg"); ensureDefault("jpg", "image/jpeg"); ensureDefault("gif", "image/gif");
  ct = ct.replace(/<Override PartName="\/ppt\/slides\/slide\d+\.xml"[^>]*\/>/g, "");
  ct = ct.replace(/<Override PartName="\/ppt\/notesSlides\/[^"]*"[^>]*\/>/g, "");
  let ctAdd = "";
  outSlides.forEach((_, i) => { ctAdd += `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`; });
  ct = ct.replace(/<\/Types>/, ctAdd + "</Types>");
  zip.file("[Content_Types].xml", ct);

  // presentation.xml.rels : keep non-slide rels, add fresh slide rels
  let pr = presRels;
  pr = pr.replace(/<Relationship[^>]*Type="[^"]*officeDocument\/2006\/relationships\/slide"[^>]*\/>/g, "");
  let maxId = 0; for (const m of pr.matchAll(/Id="rId(\d+)"/g)) maxId = Math.max(maxId, +m[1]);
  const slideRids = outSlides.map((_, i) => "rId" + (maxId + 1 + i));
  let relAdd = "";
  outSlides.forEach((_, i) => { relAdd += `<Relationship Id="${slideRids[i]}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`; });
  pr = pr.replace(/<\/Relationships>/, relAdd + "</Relationships>");
  zip.file("ppt/_rels/presentation.xml.rels", pr);

  // presentation.xml : rebuild sldIdLst
  let pxml = pres;
  const lst = "<p:sldIdLst>" + outSlides.map((_, i) => `<p:sldId id="${256 + i}" r:id="${slideRids[i]}"/>`).join("") + "</p:sldIdLst>";
  pxml = pxml.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, lst);
  zip.file("ppt/presentation.xml", pxml);

  const outType = (typeof window !== "undefined") ? "blob" : "uint8array";
  return zip.generateAsync({ type: outType, compression: "DEFLATE" });
}

export default buildFromTemplate;
