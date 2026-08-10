/*
 * parseMd.mjs — 容錯的 Markdown → 簡報模型 (deck model)
 * 同構：Node 與瀏覽器皆可用（無 Node-only API）。
 *
 * 設計原則：使用者不需遵守任何寫作規則，合法 Markdown 即可產出合理簡報。
 *   # H1            → 封面標題（可用「標題 — 副標題」分割；或用 front-matter）
 *   ## H2           → 章節頁（自動偵測「第 N 章 / Chapter N / 前導數字」，否則自動編號）
 *   ### H3          → 內容頁標題
 *   ![](img)        → 一張圖一頁（截圖頁）
 *   - / * / 1.      → 內容重點
 *   | 表格 |        → 資料列各轉成一則重點（表頭列自動略過）
 *   > 引言          → 註記（※）
 *   <!-- ppt-flow: A > B > C | 說明 --> → 流程頁
 *   <!-- ppt-skip -->                    → 略過其後的內容/章節
 * 沒有條列時，會把段落切成重點；每頁上限 6 則，超出自動拆成續頁（不截斷）。
 *
 * 回傳 { meta, deck, sections, warnings }
 */

const SKIP_SECTION_RE = /(潤稿|待辦|todo|內部備註|internal note|草稿備忘)/i;
const MAX_BULLETS = 6;

function parseFrontMatter(text) {
  const m = text.match(/^﻿?---\r?\n([\s\S]*?)\r?\n---\r?\n?/);
  if (!m) return { meta: {}, body: text };
  const meta = {};
  for (const line of m[1].split(/\r?\n/)) {
    const mm = line.match(/^([A-Za-z_][\w-]*)\s*:\s*(.*)$/);
    if (!mm) continue;
    let v = mm[2].trim().replace(/^["']|["']$/g, "");
    if (/^(true|false)$/i.test(v)) v = /^true$/i.test(v);
    meta[mm[1].toLowerCase()] = v;
  }
  return { meta, body: text.slice(m[0].length) };
}

function splitTitle(s) {
  const m = s.split(/\s+[—–\-｜|]\s+/);
  if (m.length >= 2) return { title: m[0].trim(), subtitle: m.slice(1).join(" ").trim() };
  return { title: s.trim(), subtitle: "" };
}

function detectSectionNo(title, auto) {
  let m = title.match(/^第\s*([0-9０-９]+)\s*[章節篇]\s*[、.　]?\s*(.*)$/);
  if (m) return { num: pad(cn2num(m[1])), title: (m[2] || title).trim() };
  m = title.match(/^(?:chapter|part|section)\s+(\d+)\s*[:.]?\s*(.*)$/i);
  if (m) return { num: pad(+m[1]), title: (m[2] || title).trim() };
  m = title.match(/^(\d+)\s*[、.)]\s*(.+)$/);
  if (m) return { num: pad(+m[1]), title: m[2].trim() };
  return { num: pad(auto), title: title.trim() };
}
function cn2num(s) { return parseInt(s.replace(/[０-９]/g, d => "０１２３４５６７８９".indexOf(d)), 10) || 0; }
function pad(n) { return String(n).padStart(2, "0"); }
function chunk(arr, n) { const out = []; for (let i = 0; i < arr.length; i += n) out.push(arr.slice(i, i + n)); return out; }

function proseToBullets(prose) {
  const out = [];
  for (const p of prose) {
    const parts = p.split(/(?<=[。！？!?])\s*/).map(s => s.trim()).filter(Boolean);
    for (const s of parts) out.push(s.replace(/[。]$/, ""));
  }
  return out;
}

function stripInline(s) {
  return s
    .replace(/!\[[^\]]*\]\([^)]*\)/g, "")
    .replace(/\[([^\]]*)\]\([^)]*\)/g, "$1")
    .replace(/`([^`]*)`/g, "$1")
    .replace(/\*\*([^*]+)\*\*/g, "$1")
    .replace(/\*([^*]+)\*/g, "$1")
    .replace(/~~([^~]+)~~/g, "$1")
    .trim();
}

const isTableRow = t => /^\|.*\|$/.test(t);
const isTableSep = t => isTableRow(t) && t.split("|").slice(1, -1).every(c => /^\s*:?-{2,}:?\s*$/.test(c));

export function parseMarkdown(text, opts = {}) {
  const warnings = [];
  const { meta, body } = parseFrontMatter(String(text || ""));
  const lines = body.replace(/\r\n/g, "\n").split("\n");

  const cover = {
    title: meta.title || "", subtitle: meta.subtitle || "",
    date: meta.date || "", presenter: meta.presenter || meta.author || "",
    footer: meta.footer || meta.copyright || "",
  };

  const deck = [];
  const sections = [];
  let secAuto = 0;
  let skipping = false;
  let seenSection = false;
  let curContent = null;       // { title, titled, bullets, images, prose }
  let curSectionTitle = "";
  let firstH1seen = false;

  const flush = () => {
    if (!curContent) return;
    const c = curContent; curContent = null;
    let bullets = c.bullets.length ? c.bullets.slice() : proseToBullets(c.prose);
    const base = c.title || curSectionTitle || "內容";
    const pre = !seenSection && !c.titled;      // 出現在第一個章節之前、且非明確 H3 標題 → 視為引言
    const groups = bullets.length ? chunk(bullets, MAX_BULLETS) : [];
    const contTitle = k => (k === 0 ? base : base + "（續）");
    const emit = o => { o._pre = pre; deck.push(o); };

    if (c.images.length) {
      c.images.forEach((img, i) => emit({ t: "content", title: i === 0 ? base : base, img, bullets: i === 0 ? (groups[0] || []) : [] }));
      for (let k = 1; k < groups.length; k++) emit({ t: "content", title: base + "（續）", bullets: groups[k] });
    } else if (groups.length) {
      groups.forEach((g, k) => emit({ t: "content", title: contTitle(k), bullets: g }));
    } else if (c.title) {
      emit({ t: "content", title: base, bullets: [] });
    }
  };

  const ensureContent = (title, explicit) => {
    if (!curContent) curContent = { title: title || "", titled: !!explicit, bullets: [], images: [], prose: [] };
    else if (title && (explicit || !curContent.title)) { curContent.title = title; if (explicit) curContent.titled = true; }
    return curContent;
  };

  for (let li = 0; li < lines.length; li++) {
    const line = lines[li].replace(/\s+$/, "");
    const t = line.trim();

    // directives
    if (/<!--\s*ppt-skip\s*-->/i.test(t)) { flush(); skipping = true; continue; }
    const fl = t.match(/<!--\s*ppt-flow:\s*(.*?)\s*-->/i);
    if (fl) {
      flush();
      if (!skipping) {
        const [seq, note] = fl[1].split("|");
        const steps = seq.split(/[>》→⟶]/).map(s => s.trim()).filter(Boolean);
        if (steps.length) deck.push({ t: "flow", title: "流程", steps, note: note ? note.trim() : "" });
      }
      continue;
    }
    if (/^<!--/.test(t)) continue;

    // headings
    const h = t.match(/^(#{1,6})\s+(.+)$/);
    if (h) {
      const level = h[1].length, htext = stripInline(h[2]);
      if (level === 1) {
        flush();
        if (!firstH1seen) { firstH1seen = true; if (!cover.title) Object.assign(cover, splitTitle(htext)); }
        else {
          skipping = SKIP_SECTION_RE.test(htext);
          if (!skipping) { const s = detectSectionNo(htext, ++secAuto); sections.push(s.title); deck.push({ t: "section", num: s.num, title: s.title, subtitle: "" }); curSectionTitle = s.title; seenSection = true; }
        }
        continue;
      }
      if (level === 2) {
        flush();
        skipping = SKIP_SECTION_RE.test(htext);
        if (!skipping) { const s = detectSectionNo(htext, ++secAuto); sections.push(s.title); deck.push({ t: "section", num: s.num, title: s.title, subtitle: "" }); curSectionTitle = s.title; seenSection = true; }
        continue;
      }
      flush();
      if (!skipping) ensureContent(htext, true);
      continue;
    }

    if (skipping) continue;

    // images (multiple per line ok)
    const imgRe = /!\[[^\]]*\]\(([^)\s]+)[^)]*\)/g;
    let im, hadImg = false;
    while ((im = imgRe.exec(t))) { ensureContent().images.push(decodeURI(im[1])); hadImg = true; }
    if (hadImg) continue;

    // table
    if (isTableRow(t)) {
      if (isTableSep(t)) continue;                                   // separator line
      if (li + 1 < lines.length && isTableSep(lines[li + 1].trim())) continue; // header row (next line is separator)
      const cells = t.split("|").slice(1, -1).map(c => stripInline(c.trim()));
      const key = cells[0] || "";
      const rest = cells.slice(1).filter(Boolean).join(" · ");
      const bl = rest ? `${key}：${rest}` : key;
      if (bl) ensureContent().bullets.push(bl);
      continue;
    }

    // bullets / ordered list
    const b = t.match(/^([-*+]|\d+[.)])\s+(.+)$/);
    if (b) { const txt = stripInline(b[2]); if (txt) ensureContent().bullets.push(txt); continue; }

    // blockquote → note
    if (/^>\s?/.test(t)) { const txt = stripInline(t.replace(/^>\s?/, "")); if (txt) ensureContent().bullets.push("※ " + txt); continue; }

    // blank / hr
    if (t === "" || /^---+$/.test(t) || /^\*\*\*+$/.test(t)) continue;

    // prose
    const p = stripInline(t);
    if (p) ensureContent().prose.push(p);
  }
  flush();

  // drop pre-section intro slides (no image) when the doc is section-structured
  const hasSection = deck.some(d => d.t === "section");
  let bodyDeck = deck.filter(d => !(hasSection && d._pre && !d.img));
  bodyDeck.forEach(d => { delete d._pre; });

  if (!cover.title) cover.title = opts.fallbackTitle || "簡報標題";
  const head = [{ t: "cover", title: cover.title, subtitle: cover.subtitle, date: cover.date, foot: cover.presenter }];
  if (meta.agenda !== false && sections.length >= 2) head.push({ t: "agenda", items: sections.slice(0, 12) });
  const tail = [{ t: "closing", subtitle: [cover.title, cover.subtitle].filter(Boolean).join(" · "), foot: cover.footer }];

  return { meta, deck: [...head, ...bodyDeck, ...tail], sections, warnings };
}

export default parseMarkdown;
