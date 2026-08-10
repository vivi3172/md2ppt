/*
 * theme.mjs — 從 .pptx 抽出「品牌視覺」：色彩、字型、投影片尺寸
 * 同構：接受 pptx 位元組（Uint8Array / ArrayBuffer / Buffer），用 JSZip 解析。
 *
 * 關鍵：EBM 這類範本的鮮明色（青 00BDFF、深藍 001E78）藏在「各投影片的 srgbClr」，
 * 不在 theme1.xml。因此除了讀佈景主題，也掃描所有 slide 的 srgbClr 統計「品牌色」。
 *
 * JSZip 以參數注入（同構）：Node 由 cli 傳入；瀏覽器用 window.JSZip。
 */
const EMU = 914400;

function hexOK(h) { return /^[0-9a-fA-F]{6}$/.test(h); }
function toRGB(h) { return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)]; }
function luminance([r, g, b]) { return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255; }
function saturation([r, g, b]) { const mx = Math.max(r, g, b), mn = Math.min(r, g, b); return mx === 0 ? 0 : (mx - mn) / mx; }
function hue([r, g, b]) { r/=255;g/=255;b/=255; const mx=Math.max(r,g,b),mn=Math.min(r,g,b),d=mx-mn; if(!d)return 0; let h; if(mx===r)h=((g-b)/d)%6; else if(mx===g)h=(b-r)/d+2; else h=(r-g)/d+4; return (h*60+360)%360; }

function firstMatch(re, s) { const m = re.exec(s); return m ? m[1] : ""; }

export async function deriveTheme(bytes, JSZip = (typeof globalThis !== "undefined" ? globalThis.JSZip : undefined)) {
  if (!JSZip) throw new Error("deriveTheme 需要 JSZip（Node 請以參數傳入；瀏覽器請先載入 jszip）");
  const zip = await JSZip.loadAsync(bytes);
  const read = async p => { const f = zip.file(p); return f ? await f.async("string") : ""; };

  // slide size
  const pres = await read("ppt/presentation.xml");
  let w = 13.333, h = 7.5;
  const sz = pres.match(/<p:sldSz[^>]*cx="(\d+)"[^>]*cy="(\d+)"/);
  if (sz) { w = +sz[1] / EMU; h = +sz[2] / EMU; }

  // theme colors + fonts
  const themePath = Object.keys(zip.files).find(p => /^ppt\/theme\/theme\d+\.xml$/.test(p)) || "ppt/theme/theme1.xml";
  const th = await read(themePath);
  const clr = {};
  const csBlock = firstMatch(/<a:clrScheme[\s\S]*?<\/a:clrScheme>/, th) || "";
  for (const m of csBlock.matchAll(/<a:(dk1|lt1|dk2|lt2|accent[1-6]|hlink|folHlink)>\s*<a:(?:srgbClr val|sysClr[^>]*lastClr)="([0-9A-Fa-f]{6})"/g)) clr[m[1]] = m[2].toUpperCase();
  const fontsBlock = firstMatch(/<a:fontScheme[\s\S]*?<\/a:fontScheme>/, th) || "";
  const majorLatin = firstMatch(/<a:majorFont>[\s\S]*?<a:latin typeface="([^"]*)"/, fontsBlock);
  const minorLatin = firstMatch(/<a:minorFont>[\s\S]*?<a:latin typeface="([^"]*)"/, fontsBlock);
  const majorEA = firstMatch(/<a:majorFont>[\s\S]*?<a:ea typeface="([^"]*)"/, fontsBlock);
  const minorEA = firstMatch(/<a:minorFont>[\s\S]*?<a:ea typeface="([^"]*)"/, fontsBlock);

  // brand colours: tally srgbClr across all slides
  const tally = new Map();
  for (const p of Object.keys(zip.files)) {
    if (!/^ppt\/slides\/slide\d+\.xml$/.test(p)) continue;
    const x = await read(p);
    for (const m of x.matchAll(/srgbClr val="([0-9A-Fa-f]{6})"/g)) {
      const hex = m[1].toUpperCase();
      tally.set(hex, (tally.get(hex) || 0) + 1);
    }
  }
  const entries = [...tally.entries()].filter(([h]) => hexOK(h)).map(([hex, n]) => ({ hex, n, rgb: toRGB(hex) }));
  const vivid = entries.filter(e => saturation(e.rgb) >= 0.35 && luminance(e.rgb) > 0.12 && luminance(e.rgb) < 0.95)
    .sort((a, b) => b.n - a.n);
  // brand dark = a SATURATED dark (navy), not pure black/gray
  const darks = entries.filter(e => luminance(e.rgb) < 0.30 && saturation(e.rgb) >= 0.25).sort((a, b) => b.n - a.n);

  // pick brand accent (most frequent vivid), brand dark (most frequent dark), and a warm accent if any
  const accentTheme = clr.accent1 || "2E74B5";
  const brandAccent = (vivid[0] && vivid[0].hex) || accentTheme;
  // a secondary bright (different hue) for panels
  let brandAccent2 = accentTheme;
  if (vivid.length) {
    const h0 = hue(vivid[0].rgb);
    const alt = vivid.find(e => Math.abs(hue(e.rgb) - h0) > 25) || vivid.find(e => e.hex !== brandAccent);
    if (alt) brandAccent2 = alt.hex;
  }
  const brandDark = (darks[0] && darks[0].hex) || clr.dk2 || "1F3864";
  // warm accent (orange/red) if present
  const warm = vivid.find(e => { const H = hue(e.rgb); return H >= 15 && H <= 45; });
  const brandWarm = warm ? warm.hex : (clr.accent2 || "ED7D31");

  return {
    w, h,
    colors: {
      dk1: clr.dk1 || "000000", lt1: clr.lt1 || "FFFFFF", dk2: clr.dk2 || "44546A", lt2: clr.lt2 || "E7E6E6",
      accent1: clr.accent1 || accentTheme, accent2: clr.accent2 || "ED7D31",
      brandAccent, brandAccent2, brandDark, brandWarm,
    },
    fonts: {
      majorLatin: majorLatin || "Calibri Light", minorLatin: minorLatin || "Calibri",
      cjk: majorEA || minorEA || "Microsoft JhengHei",
    },
    themePath,
  };
}

export default deriveTheme;
