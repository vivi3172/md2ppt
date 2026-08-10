/* make.js — 範本標記精靈 UI */
import { analyzeSlides, makePrototype } from "./lib/makeProto.js";

const $ = id => document.getElementById(id);
const ROLES = [["cover", "封面"], ["section", "章節頁"], ["content", "內容頁"], ["closing", "結尾頁"], ["skip", "略過（不納入）"]];
const ROLE_COLOR = { cover: "#002060", section: "#00A0D8", content: "#12b886", closing: "#6b7686", skip: "#c0c4cc" };
const state = { bytes: null, slides: [], name: "template" };

const esc = s => String(s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
const trunc = (s, n = 42) => (s.length > n ? s.slice(0, n) + "…" : s);
const nonEmpty = s => s.paragraphs.flatMap(p => p.runs).filter(r => r.text.trim());

// first non-empty run of each paragraph, in order (so fields come from DISTINCT paragraphs)
function distinctParaRuns(s) {
  const out = [];
  for (const p of s.paragraphs) { const r = p.runs.find(r => r.text.trim()); if (r) out.push(r); }
  return out;
}
function guessFields(s, role) {
  const all = nonEmpty(s);
  const dateRe = /\d{4}|20\d\d|YYYY|日期|date/i, presRe = /簡報人|報告人|講者|presenter|author/i;
  const f = {};
  if (role === "cover") {
    f.DATE = (all.find(r => dateRe.test(r.text)) || {}).id;
    f.PRESENTER = (all.find(r => presRe.test(r.text)) || {}).id;
    const used = new Set([f.DATE, f.PRESENTER].filter(Boolean));
    const rest = distinctParaRuns(s).filter(r => !used.has(r.id));
    f.TITLE = rest[0]?.id; f.SUBTITLE = rest[1]?.id;
  } else if (role === "section") {
    const dr = distinctParaRuns(s); f.SECTION = dr[0]?.id; f.SECTION_SUB = dr[1]?.id;
  } else if (role === "content") {
    f.bulletsPara = (s.bodyParas[0] != null ? "p" + s.bodyParas[0] : (s.paragraphs.find(p => p.text.trim()) || {}).id);
    const bpTxb = (s.paragraphs.find(p => p.id === f.bulletsPara) || {}).txb;
    // title from a paragraph OUTSIDE the bullets body (so它們不會搶同一個 run)
    const titlePara = s.paragraphs.find(p => p.text.trim() && p.txb !== bpTxb && p.id !== f.bulletsPara);
    f.TITLE = titlePara ? titlePara.runs.find(r => r.text.trim()).id : undefined;
    f.image = "right";
  }
  return f;
}

function runOptions(s, sel) {
  const opts = ['<option value="">（無）</option>'];
  nonEmpty(s).forEach(r => opts.push(`<option value="${r.id}" ${r.id === sel ? "selected" : ""}>${esc(trunc(r.text))}</option>`));
  return opts.join("");
}
function paraOptions(s, sel) {
  const opts = ['<option value="">（無）</option>'];
  s.paragraphs.filter(p => p.text.trim()).forEach(p => opts.push(`<option value="${p.id}" ${p.id === sel ? "selected" : ""}>${esc(trunc(p.text))}</option>`));
  return opts.join("");
}

function fieldsHtml(s, role, f) {
  const runSel = (key, label) => `<div><label class="f">${label}</label><select data-k="${key}">${runOptions(s, f[key])}</select></div>`;
  if (role === "cover") return runSel("TITLE", "主標題 TITLE") + runSel("SUBTITLE", "副標題 SUBTITLE") + runSel("DATE", "日期 DATE") + runSel("PRESENTER", "簡報人 PRESENTER");
  if (role === "section") return runSel("SECTION", "章節名 SECTION") + runSel("SECTION_SUB", "章節說明 SECTION_SUB");
  if (role === "content") {
    const img = f.image || "right";
    const imgOpt = [["right", "右側"], ["left", "左側"], ["below", "下方"], ["center", "置中"], ["none", "不放圖"]].map(([v, t]) => `<option value="${v}" ${v === img ? "selected" : ""}>${t}</option>`).join("");
    return runSel("TITLE", "標題 TITLE") +
      `<div><label class="f">條列來源 BULLETS（挑一段，會自動複製成多條）</label><select data-k="bulletsPara">${paraOptions(s, f.bulletsPara)}</select></div>` +
      `<div><label class="f">截圖位置 IMAGE</label><select data-k="image">${imgOpt}</select></div>`;
  }
  return '<div class="sub" style="margin:0">此頁不需要對應欄位。</div>';
}

function renderCard(s) {
  const role = s._role, f = s._fields;
  const roleSel = ROLES.map(([v, t]) => `<option value="${v}" ${v === role ? "selected" : ""}>${t}</option>`).join("");
  const runs = nonEmpty(s).map(r => esc(trunc(r.text, 20))).join(" ｜ ");
  return `<div class="slide" data-i="${s.index}">
    <h3><span class="idx">第 ${s.index + 1} 頁</span>
      <span class="tag" style="background:${ROLE_COLOR[role]}">${(ROLES.find(r => r[0] === role) || [])[1] || ""}</span>
      <select data-role style="max-width:180px;margin-left:auto">${roleSel}</select></h3>
    <div class="fields" data-fields>${fieldsHtml(s, role, f)}</div>
    <div class="runs">文字：${runs || "（無文字）"}</div>
  </div>`;
}

function collectCard(card, s) {
  s._role = card.querySelector("[data-role]").value;
  const f = {};
  card.querySelectorAll("[data-fields] select[data-k]").forEach(sel => { if (sel.value) f[sel.dataset.k] = sel.value; });
  s._fields = f;
}

function wireCard(card, s) {
  card.querySelector("[data-role]").onchange = e => { s._role = e.target.value; s._fields = guessFields(s, s._role); card.querySelector("[data-fields]").innerHTML = fieldsHtml(s, s._role, s._fields); card.querySelector(".tag").style.background = ROLE_COLOR[s._role]; card.querySelector(".tag").textContent = (ROLES.find(r => r[0] === s._role) || [])[1] || ""; wireFieldSelects(card, s); };
  wireFieldSelects(card, s);
}
function wireFieldSelects(card, s) { card.querySelectorAll("[data-fields] select[data-k]").forEach(sel => sel.onchange = () => collectCard(card, s)); }

async function analyze(file) {
  state.name = file.name.replace(/\.pptx$/i, "");
  state.bytes = new Uint8Array(await file.arrayBuffer());
  const { slides } = await analyzeSlides(state.bytes, window.JSZip);
  slides.forEach(s => { s._role = s.roleGuess; s._fields = guessFields(s, s._role); });
  state.slides = slides;
  $("editor").innerHTML = `<div class="card"><h2>逐頁指定角色（已自動預選，可調整）</h2><p class="sub">共 ${slides.length} 頁。每頁選一個角色；封面/章節/結尾建議各留一頁，內容頁一頁即可（它會被複製成多頁）。</p><div id="cards"></div></div>`;
  const cards = $("cards");
  slides.forEach(s => { const div = document.createElement("div"); div.innerHTML = renderCard(s); const el = div.firstElementChild; cards.appendChild(el); wireCard(el, s); });
  $("bar").classList.remove("hide");
}

async function generate() {
  document.querySelectorAll("#cards .slide").forEach(card => collectCard(card, state.slides[+card.dataset.i]));
  const assignments = state.slides.map(s => ({ index: s.index, role: s._role, fields: { TITLE: s._fields.TITLE, SUBTITLE: s._fields.SUBTITLE, DATE: s._fields.DATE, PRESENTER: s._fields.PRESENTER, SECTION: s._fields.SECTION, SECTION_SUB: s._fields.SECTION_SUB }, bulletsPara: s._fields.bulletsPara, image: s._fields.image }));
  const roles = assignments.filter(a => a.role !== "skip").map(a => a.role);
  if (!roles.includes("cover") || !roles.includes("content")) { $("status").innerHTML = "⚠ 至少需要一頁封面與一頁內容頁"; return; }
  $("status").textContent = "產生中…";
  const tidyContent = $("tidyContent") ? $("tidyContent").checked : true;
  const blob = await makePrototype(state.bytes, assignments, { JSZip: window.JSZip, tidyContent });
  const a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = state.name + "_原型.pptx"; document.body.appendChild(a); a.click(); a.remove();
  $("status").innerHTML = `<span class="ok">✔ 已產生 ${esc(state.name)}_原型.pptx</span>　回主工具「選擇範本」上傳它即可。`;
}

$("drop").onclick = () => $("pick").click();
$("pick").onchange = e => { if (e.target.files[0]) analyze(e.target.files[0]); };
$("drop").ondragover = e => { e.preventDefault(); };
$("drop").ondrop = e => { e.preventDefault(); if (e.dataTransfer.files[0]) analyze(e.dataTransfer.files[0]); };
$("gen").onclick = generate;

window.mk = { analyzeSlides, makePrototype, state, analyze, generate };
