/*
 * makeProto.mjs — 把一般 .pptx 標記成「原型範本」(Mode B 用) 的引擎
 * 同構（JSZip 注入）。主要供瀏覽器精靈使用。
 *
 * analyzeSlides(bytes, JSZip) -> [{ index, path, roleGuess, paragraphs:[{gi, txb, text, runs:[{id,text}]}], bodyParas:[gi] }]
 * makePrototype(bytes, assignments, {JSZip}) -> Promise<Uint8Array|Blob>
 *   assignments: [{ index, role:'cover'|'section'|'content'|'closing'|'skip',
 *                   fields:{ TITLE:'p2r0', SUBTITLE:'p3r0', DATE:..., PRESENTER:..., SECTION:..., SECTION_SUB:... },
 *                   bulletsPara:'p5', image:'right'|'left'|'below'|'center'|'none' }]
 */

const base = p => p.split("/").pop();
const esc = s => String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const unesc = s => String(s).replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");

// ---- parse a slide's paragraphs + runs with absolute offsets ----
function parseSlide(xml) {
  const txb = [];
  for (const m of xml.matchAll(/<p:txBody>[\s\S]*?<\/p:txBody>/g)) txb.push([m.index, m.index + m[0].length]);
  const txbOf = pos => txb.findIndex(([s, e]) => pos >= s && pos < e);
  const paras = [];
  let gi = 0;
  const pRe = /<a:p\/>|<a:p>[\s\S]*?<\/a:p>/g;
  let m;
  while ((m = pRe.exec(xml))) {
    const start = m.index, end = m.index + m[0].length, block = m[0];
    const runs = [];
    let ri = 0, rm;
    const tRe = /<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g;
    while ((rm = tRe.exec(block))) {
      const innerStart = start + rm.index + rm[0].indexOf(">" ) + 1; // after <a:t ...>
      const innerEnd = innerStart + rm[1].length;
      runs.push({ id: "p" + gi + "r" + ri, ri, text: unesc(rm[1]), innerStart, innerEnd });
      ri++;
    }
    paras.push({ gi, id: "p" + gi, start, end, txb: txbOf(start), text: runs.map(r => r.text).join(""), runs });
    gi++;
  }
  return paras;
}

function guessRole(idx, total, paras) {
  if (idx === 0) return "cover";
  if (idx === total - 1) return "closing";
  // content if some txBody holds >=2 non-empty paragraphs (a bullet list)
  const byTxb = {};
  paras.forEach(p => { if (p.text.trim()) byTxb[p.txb] = (byTxb[p.txb] || 0) + 1; });
  if (Object.values(byTxb).some(n => n >= 2)) return "content";
  return "section";
}

export async function analyzeSlides(bytes, JSZip) {
  const zip = await JSZip.loadAsync(bytes);
  const read = async p => { const f = zip.file(p); return f ? await f.async("string") : ""; };
  const presRels = await read("ppt/_rels/presentation.xml.rels");
  const relMap = {};
  for (const m of presRels.matchAll(/Id="(rId\d+)"[^>]*Target="(slides\/slide\d+\.xml)"/g)) relMap[m[1]] = "ppt/" + m[2];
  const pres = await read("ppt/presentation.xml");
  const order = [...pres.matchAll(/<p:sldId[^>]*r:id="(rId\d+)"/g)].map(m => m[1]);
  const paths = order.map(r => relMap[r]).filter(Boolean);
  const out = [];
  paths.forEach((path, i) => {});
  for (let i = 0; i < paths.length; i++) {
    const xml = await read(paths[i]);
    const paras = parseSlide(xml);
    const byTxb = {}; paras.forEach(p => { if (p.text.trim()) (byTxb[p.txb] = byTxb[p.txb] || []).push(p.gi); });
    const bodyParas = (Object.values(byTxb).sort((a, b) => b.length - a.length)[0] || []);
    out.push({
      index: i, path: paths[i], roleGuess: guessRole(i, paths.length, paras),
      paragraphs: paras.map(p => ({ gi: p.gi, id: p.id, txb: p.txb, text: p.text, runs: p.runs.map(r => ({ id: r.id, text: r.text })) })),
      bodyParas,
    });
  }
  return { slides: out };
}

// ---- apply assignments to build the marked, trimmed prototype ----
function frameXml(pos, W, H) {
  const box = {
    right:  [0.40, 0.21, 0.57, 0.64], left: [0.03, 0.21, 0.57, 0.64],
    below:  [0.08, 0.34, 0.84, 0.60], center: [0.15, 0.24, 0.70, 0.62],
  }[pos] || [0.40, 0.21, 0.57, 0.64];
  const x = Math.round(box[0] * W), y = Math.round(box[1] * H), cx = Math.round(box[2] * W), cy = Math.round(box[3] * H);
  return `<p:sp><p:nvSpPr><p:cNvPr id="90" name="{{IMAGE}}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>{{IMAGE}}</a:t></a:r></a:p></p:txBody></p:sp>`;
}

// 找出一個 shape 元素的結尾（grpSp 需平衡處理巢狀群組）
function matchShapeEnd(s, start, tag) {
  if (tag !== "grpSp") { const c = s.indexOf("</p:" + tag + ">", start); return c < 0 ? s.length : c + ("</p:" + tag + ">").length; }
  const re = /<p:grpSp[\s>]|<\/p:grpSp>/g; re.lastIndex = start; let depth = 0, m;
  while ((m = re.exec(s))) { if (m[0] === "</p:grpSp>") { if (--depth === 0) return m.index + m[0].length; } else depth++; }
  return s.length;
}
// 內容頁自動整理，保留：含標記(標題/條列/截圖)的版位、圖片/logo、大面積背景；
// 移除：客製文字區塊，以及小面積的自由裝飾(空色塊/殘留標註)，避免與截圖／條列打架。
function tidyContentShapes(xml, W, H) {
  const open = "<p:spTree>", oi = xml.indexOf(open); if (oi < 0) return xml;
  const ci = xml.lastIndexOf("</p:spTree>"); if (ci < 0) return xml;
  const head = xml.slice(0, oi + open.length), tail = xml.slice(ci);
  const inner = xml.slice(oi + open.length, ci);
  const gm = inner.match(/^([\s\S]*?<\/p:grpSpPr>)/); let prefix = "", rest = inner;
  if (gm) { prefix = gm[1]; rest = inner.slice(gm[1].length); }
  const TOKEN = /\{\{(TITLE|BULLETS|IMAGE|SECTION|SECTION_SUB|DATE|PRESENTER)\}\}/;
  const areaFrac = c => { const m = c.match(/<a:ext cx="(\d+)" cy="(\d+)"\/>/); return m ? (+m[1] * +m[2]) / (W * H) : null; };
  const out = []; let i = 0, ptr = 0;
  while (i < rest.length) {
    const mm = rest.slice(i).match(/<p:(sp|grpSp|pic|graphicFrame|cxnSp)[\s>]/);
    if (!mm) break;
    const start = i + mm.index, tag = mm[1], end = matchShapeEnd(rest, start, tag);
    if (start > ptr) out.push(rest.slice(ptr, start));
    const child = rest.slice(start, end);
    const text = (child.match(/<a:t[^>]*>([\s\S]*?)<\/a:t>/g) || []).map(t => t.replace(/<[^>]+>/g, "")).join("").trim();
    let keep;
    if (TOKEN.test(child)) keep = true;              // 標記版位（標題/條列/截圖）
    else if (tag === "pic") keep = true;             // 圖片 / logo / 照片
    else if (text) keep = false;                     // 客製文字區塊 → 移除
    else { const a = areaFrac(child); keep = (a === null || a >= 0.4); } // 無文字：只留大背景
    if (keep) out.push(child);
    ptr = end; i = end;
  }
  out.push(rest.slice(ptr));
  return head + prefix + out.join("") + tail;
}

function markSlideXml(xml, a, W, H, tidy) {
  const paras = parseSlide(xml);
  const findRun = rid => { for (const p of paras) for (const r of p.runs) if (r.id === rid) return { p, r }; return null; };
  const F = a.fields || {};
  const targets = new Set(Object.values(F).filter(Boolean)); // never blank a run that is itself an assigned field
  const edits = []; // {start,end,rep}
  const setRun = (rid, text) => { const f = findRun(rid); if (!f) return; edits.push({ start: f.r.innerStart, end: f.r.innerEnd, rep: esc(text) }); };
  const blankSiblings = (rid) => { const f = findRun(rid); if (!f) return; f.p.runs.forEach(r => { if (r.id !== rid && !targets.has(r.id)) edits.push({ start: r.innerStart, end: r.innerEnd, rep: "" }); }); };

  const put = (field, token) => { if (F[field]) { blankSiblings(F[field]); setRun(F[field], token); } };

  if (a.role === "cover") { put("TITLE", "{{TITLE}}"); put("SUBTITLE", "{{SUBTITLE}}"); put("DATE", "{{DATE}}"); put("PRESENTER", "{{PRESENTER}}"); }
  else if (a.role === "section") { put("SECTION", "{{SECTION}}"); put("SECTION_SUB", "{{SECTION_SUB}}"); }
  else if (a.role === "content") {
    put("TITLE", "{{TITLE}}");
    if (a.bulletsPara) {
      const bp = paras.find(p => p.id === a.bulletsPara);
      if (bp) {
        // first run -> {{BULLETS}}, blank others; remove sibling paragraphs in same txBody
        if (bp.runs[0]) { edits.push({ start: bp.runs[0].innerStart, end: bp.runs[0].innerEnd, rep: "{{BULLETS}}" }); bp.runs.slice(1).forEach(r => edits.push({ start: r.innerStart, end: r.innerEnd, rep: "" })); }
        paras.forEach(p => { if (p.txb === bp.txb && p.gi !== bp.gi) edits.push({ start: p.start, end: p.end, rep: "" }); });
      }
    }
  }
  // drop overlapping edits (safety: e.g. same run picked for two fields) → never corrupt XML
  edits.sort((x, y) => x.start - y.start || x.end - y.end);
  const kept = []; let lastEnd = -1;
  for (const e of edits) { if (e.start >= lastEnd) { kept.push(e); lastEnd = e.end; } }
  // apply desc by start
  kept.sort((x, y) => y.start - x.start);
  for (const e of kept) xml = xml.slice(0, e.start) + e.rep + xml.slice(e.end);
  // image frame (content only)
  if (a.role === "content" && a.image && a.image !== "none") xml = xml.replace("</p:spTree>", frameXml(a.image, W, H) + "</p:spTree>");
  // 內容頁自動整理（預設開）：移除多餘客製文字區塊，只留標題/條列/截圖與背景裝飾
  if (a.role === "content" && tidy) xml = tidyContentShapes(xml, W, H);
  return xml;
}

export async function makePrototype(bytes, assignments, opts) {
  const { JSZip } = opts;
  const zip = await JSZip.loadAsync(bytes);
  const read = async p => { const f = zip.file(p); return f ? await f.async("string") : ""; };
  const presRels = await read("ppt/_rels/presentation.xml.rels");
  const relMap = {};
  for (const m of presRels.matchAll(/Id="(rId\d+)"[^>]*Target="(slides\/slide\d+\.xml)"/g)) relMap[m[1]] = "ppt/" + m[2];
  const pres = await read("ppt/presentation.xml");
  const order = [...pres.matchAll(/<p:sldId[^>]*r:id="(rId\d+)"/g)].map(m => m[1]);
  const paths = order.map(r => relMap[r]).filter(Boolean);
  const sz = pres.match(/<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"/); const W = sz ? +sz[1] : 12192000, H = sz ? +sz[2] : 6858000;

  const aByIndex = {}; assignments.forEach(a => aByIndex[a.index] = a);

  // decide kept slides (non-skip, has a role)
  const keep = [];
  for (let i = 0; i < paths.length; i++) { const a = aByIndex[i]; if (a && a.role && a.role !== "skip") keep.push({ i, path: paths[i], a }); }
  if (!keep.length) throw new Error("請至少指定一頁的角色");

  // mark kept slide XMLs in place; collect their rels/original file names
  const tidy = opts.tidyContent !== false;   // 預設開啟內容頁自動整理
  const keptPaths = new Set(keep.map(k => k.path));
  for (const k of keep) {
    const xml = await read(k.path);
    zip.file(k.path, markSlideXml(xml, k.a, W, H, tidy));
  }
  // remove non-kept slides + their rels; remove notes
  for (const p of paths) if (!keptPaths.has(p)) { zip.remove(p); zip.remove("ppt/slides/_rels/" + base(p) + ".rels"); }
  Object.keys(zip.files).filter(n => /^ppt\/notesSlides\//.test(n)).forEach(n => zip.remove(n));
  // strip notes rels from kept slides
  for (const k of keep) { const rp = "ppt/slides/_rels/" + base(k.path) + ".rels"; const r = await read(rp); if (r) zip.file(rp, r.replace(/<Relationship[^>]*Type="[^"]*notesSlide"[^>]*\/>/g, "")); }

  // presentation.xml.rels: keep non-slide + kept-slide rels only
  let pr = presRels;
  const keptRids = new Set(order.filter(rid => keptPaths.has(relMap[rid])));
  pr = pr.replace(/<Relationship[^>]*\/>/g, tag => {
    const idm = tag.match(/Id="(rId\d+)"/); const tgt = tag.match(/Target="(slides\/slide\d+\.xml)"/);
    if (tgt) return keptRids.has(idm[1]) ? tag : ""; // drop non-kept slide rels
    return tag;
  });
  zip.file("ppt/_rels/presentation.xml.rels", pr);

  // presentation.xml sldIdLst: keep only kept, in original order
  let pxml = pres;
  const keptOrder = order.filter(rid => keptRids.has(rid));
  const lst = "<p:sldIdLst>" + keptOrder.map((rid, i) => `<p:sldId id="${256 + i}" r:id="${rid}"/>`).join("") + "</p:sldIdLst>";
  pxml = pxml.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, lst);
  zip.file("ppt/presentation.xml", pxml);

  // [Content_Types].xml: drop overrides for removed slides + notes
  let ct = await read("[Content_Types].xml");
  const keptSlideNames = new Set(keep.map(k => "/" + k.path));
  ct = ct.replace(/<Override PartName="(\/ppt\/slides\/slide\d+\.xml)"[^>]*\/>/g, (tag, part) => keptSlideNames.has(part) ? tag : "");
  ct = ct.replace(/<Override PartName="\/ppt\/notesSlides\/[^"]*"[^>]*\/>/g, "");
  zip.file("[Content_Types].xml", ct);

  // delete ppt/media/* no longer referenced by any .rels (skipped slides may orphan media)
  // NOTE: skip folder entries (dir) — zip.remove() on a folder deletes ALL its contents.
  const refs = new Set();
  for (const n of Object.keys(zip.files)) if (n.endsWith(".rels")) { const r = await read(n); for (const m of r.matchAll(/Target="[^"]*?media\/([^"/]+)"/g)) refs.add(m[1]); }
  for (const n of Object.keys(zip.files)) { const b = n.split("/").pop(); if (/^ppt\/media\//.test(n) && b && !zip.files[n].dir && !refs.has(b)) zip.remove(n); }

  const outType = (typeof window !== "undefined") ? "blob" : "uint8array";
  return zip.generateAsync({ type: outType, compression: "DEFLATE" });
}

export default { analyzeSlides, makePrototype };
