/* app.js — MD2PPT 網頁精靈邏輯（純瀏覽器） */
import { parseMarkdown } from "./lib/parseMd.js";
import { deriveTheme } from "./lib/theme.js";
import { renderDeck } from "./lib/render.js";
import { buildFromTemplate } from "./lib/fromTemplate.js";

const $ = id => document.getElementById(id);
const IMG_EXT = /\.(png|jpe?g|gif|webp)$/i;

const state = { mdName: "", mdText: "", images: new Map(), tplMode: "default", tplBytes: null, tplName: "內建範本", lastBlob: null, outName: "簡報.pptx" };

/* ---------- helpers ---------- */
function u8(ab) { return ab instanceof Uint8Array ? ab : new Uint8Array(ab); }
function imgSize(bytes) {
  const b = u8(bytes);
  if (b.length > 24 && b[0] === 0x89 && b[1] === 0x50) return { w: (b[16] << 24 | b[17] << 16 | b[18] << 8 | b[19]) >>> 0, h: (b[20] << 24 | b[21] << 16 | b[22] << 8 | b[23]) >>> 0 };
  if (b[0] === 0xff && b[1] === 0xd8) { // jpeg
    let o = 2; const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
    while (o < b.length) { if (b[o] !== 0xff) { o++; continue; } const m = b[o + 1];
      if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { h: dv.getUint16(o + 5), w: dv.getUint16(o + 7) };
      o += 2 + dv.getUint16(o + 2); } }
  return { w: 1600, h: 900 };
}
function b64(bytes) { const b = u8(bytes); let s = ""; const C = 0x8000; for (let i = 0; i < b.length; i += C) s += String.fromCharCode.apply(null, b.subarray(i, i + C)); return btoa(s); }
function extOf(name) { return /\.jpe?g$/i.test(name) ? "jpeg" : /\.gif$/i.test(name) ? "gif" : /\.webp$/i.test(name) ? "webp" : "png"; }
function mime(name) { return "image/" + extOf(name); }
const readAB = file => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsArrayBuffer(file); });
const readText = file => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsText(file, "utf-8"); });

async function ingestFiles(files) {
  let md = null; const imgs = new Map(); const mdCandidates = [];
  for (const f of files) {
    if (/\.md$/i.test(f.name)) mdCandidates.push(f);
    else if (IMG_EXT.test(f.name)) { const ab = await readAB(f); const bytes = u8(ab); imgs.set(f.name.toLowerCase(), { data: mime(f.name) + ";base64," + b64(bytes), bytes, ext: extOf(f.name), ...imgSize(bytes) }); }
  }
  // prefer shallowest / non-README md
  mdCandidates.sort((a, b) => (a.webkitRelativePath || a.name).split("/").length - (b.webkitRelativePath || b.name).split("/").length);
  md = mdCandidates.find(f => !/readme/i.test(f.name)) || mdCandidates[0];
  if (!md) throw new Error("找不到 .md 檔");
  state.mdName = md.name.replace(/\.md$/i, "");
  state.mdText = await readText(md);
  state.images = imgs;
}

function imageResolver(rel) {
  const base = String(rel).split(/[\\/]/).pop().toLowerCase();
  return state.images.get(base) || null;
}

async function templateBytes() {
  if (state.tplMode === "upload" && state.tplBytes) return state.tplBytes;
  const r = await fetch("./templates/Default.pptx"); if (!r.ok) throw new Error("載入內建範本失敗"); return new Uint8Array(await r.arrayBuffer());
}

async function hasMarkers(bytes) {
  const zip = await window.JSZip.loadAsync(bytes);
  for (const n of Object.keys(zip.files)) if (/^ppt\/slides\/slide\d+\.xml$/.test(n)) { if (/\{\{[A-Z_]+\}\}/.test(await zip.file(n).async("string"))) return true; }
  return false;
}
async function generate() {
  const { deck, warnings } = parseMarkdown(state.mdText, { fallbackTitle: state.mdName });
  const tpl = await templateBytes();
  let blob, mode;
  if (await hasMarkers(tpl)) {
    mode = "B";
    blob = await buildFromTemplate(tpl, deck, { JSZip: window.JSZip, image: imageResolver });
  } else {
    mode = "A";
    const theme = await deriveTheme(tpl, window.JSZip);
    const pres = renderDeck(deck, theme, { PptxGenJS: window.PptxGenJS, image: imageResolver, footerText: state.mdName });
    blob = await pres.write({ outputType: "blob" });
  }
  state.lastBlob = blob; state.outName = state.mdName + "_簡報.pptx";
  return { blob, deck, warnings, mode };
}
function download() { if (!state.lastBlob) return; const a = document.createElement("a"); a.href = URL.createObjectURL(state.lastBlob); a.download = state.outName; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000); }

// 下載「寫得好的範例包」（.md + images，客戶端打包）
async function downloadSample() {
  const zip = new window.JSZip(); const root = zip.folder("範例簡報"); const img = root.folder("images");
  const add = async (url, folder, name) => { const r = await fetch(url); if (!r.ok) throw new Error("範例檔載入失敗（" + name + "）"); folder.file(name, await r.arrayBuffer()); };
  await add("./sample/" + encodeURIComponent("範例簡報.md"), root, "範例簡報.md");
  await add("./sample/images/01-dashboard.png", img, "01-dashboard.png");
  await add("./sample/images/02-editor.png", img, "02-editor.png");
  const blob = await zip.generateAsync({ type: "blob" });
  const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = "MD2PPT範例包.zip"; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}

/* ---------- preview ---------- */
const TG = { cover: ["封面", "#002060"], agenda: ["目錄", "#2E6FD6"], section: ["章節", "#00A0D8"], content: ["內容", "#12b886"], flow: ["流程", "#8b5cf6"], closing: ["結尾", "#6b7686"] };
function buildPreview() {
  const { deck, warnings } = parseMarkdown(state.mdText, { fallbackTitle: state.mdName });
  const secs = deck.filter(d => d.t === "section").length;
  const imgs = deck.filter(d => d.t === "content" && d.img).length;
  $("stSlides").textContent = deck.length; $("stSecs").textContent = secs; $("stImgs").textContent = imgs;
  // 貼心提醒（不影響產生）：分頁過多 / 重點過長
  const contents = deck.filter(d => d.t === "content");
  const hints = [];
  const cont = contents.filter(d => /（續）/.test(d.title || "")).length;
  if (cont) hints.push(`有 ${cont} 頁因重點較多自動分頁；想更精簡，可把內容拆成不同 ### 段落`);
  const longB = contents.reduce((n, d) => n + (d.bullets || []).filter(b => b.replace(/^※\s*/, "").length > 45).length, 0);
  if (longB) hints.push(`有 ${longB} 條重點偏長，建議「一句一重點」會更好讀`);
  const all = [...warnings, ...hints];
  $("warnWrap").innerHTML = all.length ? `<div class="warnbox"><b>💡 小建議（不影響產生）</b><br>` + all.map(w => "· " + w).join("<br>") + "</div>" : "";
  const rows = deck.map((d, i) => { const [lbl, col] = TG[d.t] || ["", "#999"]; const t = d.title || d.subtitle || (d.items ? d.items.join("、") : "") || ""; const extra = d.img ? ` <span class="muted">🖼 ${String(d.img).split("/").pop()}</span>` : (d.bullets && d.bullets.length ? ` <span class="muted">· ${d.bullets.length} 重點</span>` : ""); return `<tr><td style="width:34px;color:#9aa3b2">${i + 1}</td><td style="width:76px"><span class="tg" style="background:${col}">${lbl}</span></td><td>${escapeHtml(t)}${extra}</td></tr>`; }).join("");
  $("slideTable").innerHTML = rows;
}
function escapeHtml(s) { return String(s).replace(/[&<>]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c])); }

/* ---------- wizard ---------- */
function goto(step) {
  for (let i = 1; i <= 4; i++) { $("p" + i).classList.toggle("on", i === step); const t = $("tab" + i); t.classList.toggle("on", i === step); t.classList.toggle("done", i < step); }
  if (step === 3) buildPreview();
  if (step === 4) runGenerate();
}
async function runGenerate() {
  $("working").classList.remove("hide"); $("finished").classList.add("hide"); $("failed").classList.add("hide");
  try { await generate(); download(); $("working").classList.add("hide"); $("finished").classList.remove("hide"); }
  catch (e) { console.error(e); $("working").classList.add("hide"); $("failed").classList.remove("hide"); $("errMsg").textContent = (e && e.message) || String(e); }
}
function showContentInfo() {
  $("contentInfo").innerHTML = `<div style="background:#f0faff;border:1px solid #cdeaff;border-radius:10px;padding:14px">✅ 已載入內容：<b>${escapeHtml(state.mdName)}.md</b> ｜ 圖片 <b>${state.images.size}</b> 張<div class="muted" style="margin-top:4px">${[...state.images.keys()].slice(0, 6).map(escapeHtml).map(k => `<span class="pill">${k}</span>`).join("")}${state.images.size > 6 ? " …" : ""}</div></div>`;
  $("next1").disabled = false;
}

/* ---------- events ---------- */
function wire() {
  const drop = $("drop");
  $("btnFolder").onclick = () => $("pickFolder").click();
  $("btnMd").onclick = () => $("pickMd").click();
  if ($("btnSample")) $("btnSample").onclick = () => downloadSample().catch(e => alert(e.message || e));
  drop.onclick = () => $("pickFolder").click();
  $("pickFolder").onchange = async e => { try { await ingestFiles([...e.target.files]); showContentInfo(); } catch (err) { alert(err.message); } };
  $("pickMd").onchange = async e => { try { await ingestFiles([...e.target.files]); showContentInfo(); } catch (err) { alert(err.message); } };
  drop.ondragover = e => { e.preventDefault(); drop.classList.add("hot"); };
  drop.ondragleave = () => drop.classList.remove("hot");
  drop.ondrop = async e => { e.preventDefault(); drop.classList.remove("hot"); const items = e.dataTransfer.files; if (items && items.length) { try { await ingestFiles([...items]); showContentInfo(); } catch (err) { alert(err.message); } } };

  $("next1").onclick = () => goto(2);
  $("back2").onclick = () => goto(1);
  $("next2").onclick = () => goto(3);
  $("back3").onclick = () => goto(2);
  $("next3").onclick = () => goto(4);
  $("back4").onclick = () => goto(3);
  $("restart").onclick = () => location.reload();
  $("dl").onclick = download;

  // landing ↔ wizard
  const home = $("home"), app = $("app"), headerHome = $("headerHome"), logoHome = $("logoHome");
  const goHome = () => { app.classList.add("hide"); home.classList.remove("hide"); if (headerHome) headerHome.classList.add("hide"); window.scrollTo(0, 0); };
  const goApp = () => { home.classList.add("hide"); app.classList.remove("hide"); if (headerHome) headerHome.classList.remove("hide"); window.scrollTo(0, 0); };
  if ($("goApp")) $("goApp").onclick = goApp;
  if (headerHome) headerHome.onclick = goHome;
  if (logoHome) logoHome.onclick = goHome;

  const selTpl = mode => { state.tplMode = mode; $("optDefault").classList.toggle("sel", mode === "default"); $("optUpload").classList.toggle("sel", mode === "upload"); };
  $("optDefault").onclick = () => selTpl("default");
  $("optUpload").onclick = () => selTpl("upload");
  $("btnTpl").onclick = e => { e.stopPropagation(); $("pickTpl").click(); };
  $("pickTpl").onchange = async e => { const f = e.target.files[0]; if (!f) return; state.tplBytes = new Uint8Array(await readAB(f)); state.tplName = f.name; $("upName").textContent = "已選：" + f.name; selTpl("upload"); };
}
wire();

/* expose for automated testing */
window.md2ppt = { parseMarkdown, deriveTheme, renderDeck, buildFromTemplate, generate, state, imgSize };
