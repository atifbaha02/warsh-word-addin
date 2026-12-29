/* Warsh (Mushaf Muhammadi) – Word add-in task pane
 * Text source: the Moroccan Mushaf Muhammadi in the AALMAGHRIBI font encoding.
 */
(function () {
  "use strict";

  // ---------------------------------------------------------------- settings
  const DEFAULTS = {
    font: "AALMAGHRIBI",
    size: 26,
    textColor: "#000000",
    tashkil: "same",           // color | same | none
    tashkilTint: "Red",        // Red | Green | Blue | Orange (one colour font each)
    showNums: true,
    numColor: "#c00000",
    basmala: true,
    basmalaColor: "#c00000",
    title: false,
    showMarkers: true,
    brackets: "ornate",
    ref: "none",
    refFont: "AALMAGHRIBI",
    refSize: 16,
    mode: "paragraph",
    align: "both",
  };
  const KEY = "warsh-word-settings-v1";
  let S = load();

  function load() {
    try {
      const saved = JSON.parse(localStorage.getItem(KEY) || "null");
      // settings saved before the tashkil option existed: those users have had coloured signs until now
      if (saved && !saved.tashkil) saved.tashkil = "color";
      return Object.assign({}, DEFAULTS, saved);
    }
    catch (e) { return Object.assign({}, DEFAULTS); }
  }
  function save() { try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) { /* ignore */ } }

  const BRACKETS = { none: ["", ""], ornate: ["﴿", "﴾"], guillemets: ["«", "»"], braces: ["{", "}"] };
  // Hizb / quarter markers used in this mushaf's encoding
  const MARKERS = /[®©¥¤]\s*/g;
  const BASMALA = "بِسْمِ ۱للَّهِ ۱لرَّحْمَـٰنِ ۱لرَّحِيمِ";

  // ---------------------------------------------------------------- tashkil
  /* Signs that are separate characters in the AALMAGHRIBI encoding.
   * ZERO: drawn over/under a letter (no width). SPACED: take their own width
   * (small alef, small waw/ya, silah, tas-hil dots, naql dash). Hamzas are letters. */
  const ZERO = "\u0609\u060A\u060B\u0610\u0613-\u0617\u064B-\u0653\u0656-\u065C\u0670\u06E2\u06E3\u06EB-\u06ED\uFC62\uFE72";
  const SPACED = "\u061B\u00D7\u002A\u002C\u002D\u002E\u002F\u003B\u00B0\u00BF\u2014\u2019\u201C\u201D\u201E\uFBE6\uFBE7\uFE7A\uFE7C\uFE7D";
  const HAMZA_COMBO = "\u0614-\u0617";            // hamza + vowel drawn as one sign
  const SPACED_RE = new RegExp("[" + SPACED + "]", "g");
  const ZERO_RE = new RegExp("[" + ZERO + "]", "g");
  // tatweel that only carries signs disappears with them (unless a hamza sits on it)
  const CARRIER = new RegExp("\u0640+[" + ZERO + SPACED + "]+(?![\u0654\u0655" + ZERO + "])\u0640*", "g");
  // letters whose glyph has a sign drawn into it -> the plain letter
  const PLAIN = {
    "\u00A2": "يدى", "\u00A1": "لا", "\u00A3": "ل", "\u060F": "ء", "\u0622": "ا", "\uFE82": "ا",
    "\u0671": "أ", "\uFB50": "أ", "\uFE7B": "أ", "\uFE79": "ا", "\u0679": "لئ", "\u0681": "ى",
    "\u0686": "ل", "\u06A6": "ڤ", "\uFB7D": "ڤ", "\uFBB2": "ذى", "\uFBEB": "منا", "\uFE7E": "لى",
  };
  const PLAIN_RE = new RegExp("[" + Object.keys(PLAIN).join("") + "]", "g");

  function stripTashkil(t) {
    return t
      .replace(new RegExp("ي[" + HAMZA_COMBO + "]", "g"), "ئ")
      .replace(new RegExp("[" + HAMZA_COMBO + "]", "g"), "\u0654")
      .replace(/\u0640+(\u0655)\u0640*\uFBE7/g, "\u0640$1")
      .replace(CARRIER, "")
      .replace(ZERO_RE, "").replace(SPACED_RE, "")
      .replace(/["'\u00E8\u06F0-\u06F9]/g, "ا")      // all the hamzat-wasl alefs
      .replace(PLAIN_RE, (c) => PLAIN[c])
      .replace(/لئ/g, "لـئ");                       // the font's joined "لئ" has vowels drawn in
  }
  // Applies to Quran text runs only (never to verse numbers, brackets or references)
  const isQuran = (k) => k === "text" || k === "basmala" || k === "title";
  /* Word (Mac) and browsers paint a sign in the colour of the letter that carries it, whatever
   * colour its own run has. So the colour lives in the font: in "AALMAGHRIBI Tashkil Red" (COLR/CPAL)
   * the signs are red by design and the letters follow the normal text colour. */
  const tintFont = () => "AALMAGHRIBI Tashkil " + S.tashkilTint;
  let plainOnly = false;   // true while inserting on a computer that lacks the colour fonts
  const quranFont = () => (S.tashkil === "color" && !plainOnly ? tintFont() : S.font);

  // AALMAGHRIBI draws : [ ] and digits as mushaf signs, so a reference needs an ordinary Arabic font
  const sideFont = (k) => (k === "ref" && /^AALMAGHRIBI/i.test(S.refFont.trim()) ? "Traditional Arabic" : S.refFont);

  function hasLocalFont(name) {
    const c = document.createElement("canvas").getContext("2d"), t = "بسم الله وليّ";
    return ["monospace", "serif"].some((fb) => {
      c.font = "60px " + fb; const w = c.measureText(t).width;
      c.font = '60px "' + name + '", ' + fb; return Math.abs(c.measureText(t).width - w) > 0.5;
    });
  }
  // Only sure when the base font is visible to the panel and the colour one is not
  const tintMissing = () => S.tashkil === "color" && hasLocalFont("AALMAGHRIBI") && !hasLocalFont(tintFont());

  // ---------------------------------------------------------------- helpers
  const $ = (id) => document.getElementById(id);
  let Q = null;        // { surahs: [{n,h,b,v:[...]}] }
  let INDEX = null;    // per-surah normalized search streams
  let inOffice = false;

  function status(msg, cls) {
    const f = $("status"); f.textContent = msg || ""; f.className = cls || "";
  }
  function esc(s) {
    return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }
  function hex(c) { return String(c || "#000000").replace("#", "").toUpperCase(); }

  /* Normalise both the Mushaf text (in its special font encoding) and what
   * the user types (ordinary Arabic spelling) to the same bare skeleton:
   * no diacritics, no alifs/hamzas, unified ya/ta-marbuta, no doubled letters. */
  function norm(s) {
    s = String(s)
      // composite glyphs of this font
      .replace(/\uFBB2/g, "ذي").replace(/\u00A2/g, "يدي").replace(/\u00A1/g, "لا").replace(/\u00A3/g, "ل")
      .replace(/\u0679/g, "لي").replace(/\u0681/g, "ي").replace(/\uFE7E/g, "لي").replace(/\uFBEB/g, "منا")
      .replace(/[\u06A6\uFB7D]/g, "ل").replace(/[\uFBE6\uFBE7\uFE79-\uFE7D\uFC62\uFE72]/g, "")
      .normalize("NFKC")
      .replace(/ڤ/g, "ل").replace(/ژ/g, "ك").replace(/چ/g, "لا")
      .replace(/[ېۍ]/g, "ي")
      .replace(/[ىئ]/g, "ي").replace(/ؤ/g, "و").replace(/ة/g, "ه")
      .replace(/[^ء-غف-ي]/g, "")   // letters only (drops marks, tatweel, symbols, spaces)
      .replace(/[ءآأإا]/g, "")
      .replace(/(.)\1+/g, "$1");
    return s;
  }

  function buildIndex() {
    INDEX = Q.surahs.map((su) => {
      let text = "", starts = [];
      su.v.forEach((v) => { starts.push(text.length); text += norm(v); });
      return { text, starts };
    });
  }
  function verseAt(starts, pos) {
    let lo = 0, hi = starts.length - 1;
    while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (starts[mid] <= pos) lo = mid; else hi = mid - 1; }
    return lo + 1; // 1-based
  }

  function verseText(si, vi) {
    let t = Q.surahs[si].v[vi - 1];
    if (!S.showMarkers) t = t.replace(MARKERS, "");
    return t.trim();
  }

  function refLabel(si, a, b) {
    const name = Q.surahs[si].n, r = a === b ? String(a) : a + "-" + b;
    switch (S.ref) {
      case "square": return "[" + name + ": " + r + "]";
      case "paren": return "(" + name + ": " + r + ")";
      case "square-full": return "[سورة " + name + "، " + (a === b ? "الآية " : "الآيات ") + r + "]";
      default: return "";
    }
  }

  /* A passage is described as a list of blocks; each block is a list of runs.
   * kind: title | basmala | body */
  function buildPassage(si, a, b) {
    const su = Q.surahs[si];
    const blocks = [];
    const body = { kind: "body", runs: [] };
    if (S.title) blocks.push({ kind: "title", runs: [{ t: "[" + su.h + "]", k: "title" }] });
    if (a === 1 && su.b && S.basmala) {
      if (S.mode === "paragraph") blocks.push({ kind: "basmala", runs: [{ t: BASMALA, k: "basmala" }] });
      else body.runs.push({ t: BASMALA + " ", k: "basmala" });
    }
    const [open, close] = BRACKETS[S.brackets] || BRACKETS.none;
    if (open) body.runs.push({ t: open, k: "bracket" });
    for (let v = a; v <= b; v++) {
      body.runs.push({ t: verseText(si, v) + (S.showNums || v < b ? " " : ""), k: "text" });
      if (S.showNums) body.runs.push({ t: "(" + v + ")" + (v < b ? " " : ""), k: "num" });
    }
    if (close) body.runs.push({ t: close, k: "bracket" });
    const ref = refLabel(si, a, b);
    if (ref) body.runs.push({ t: " " + ref, k: "ref" });
    blocks.push(body);
    if (S.tashkil === "none") blocks.forEach((bl) => bl.runs.forEach((r) => { if (isQuran(r.k)) r.t = stripTashkil(r.t); }));
    return blocks;
  }

  // ---------------------------------------------------------------- preview
  function runColor(k) {
    return k === "num" ? S.numColor : k === "basmala" ? S.basmalaColor : k === "ref" ? "inherit" : S.textColor;
  }
  // the panel uses its own web copies of the fonts, so the preview is right even before installing them
  function previewFamily() {
    const own = S.tashkil === "color" ? '"WarshWeb ' + S.tashkilTint + '"' : S.font === "AALMAGHRIBI" ? '"WarshWeb"' : '"' + S.font + '"';
    return own + ', "WarshWeb", var(--mushaf)';
  }
  function passageHtml(blocks) {
    return blocks.map((bl) => '<span class="' + ({ title: "ttl", basmala: "bsm" }[bl.kind] || "") + '">' +
      bl.runs.map((r) => {
        const cls = { num: "num", bracket: "br", ref: "ref" }[r.k] || "";
        const fam = isQuran(r.k) ? ";font-family:" + previewFamily().replace(/"/g, "'")
          : r.k === "ref" || r.k === "bracket" ? ";font-family:" + (sideFont(r.k) === "AALMAGHRIBI" ? "WarshWeb" : "'" + sideFont(r.k).replace(/['";]/g, "") + "'") + ", serif" : "";
        return '<span class="' + cls + '" style="color:' + esc(runColor(r.k)) + esc(fam).replace(/&#39;/g, "'") + '">' + esc(r.t) + "</span>";
      }).join("") + "</span>").join("");
  }

  function currentRange() {
    const si = +$("surah").value;
    const n = Q.surahs[si].v.length;
    let a = Math.min(Math.max(1, parseInt($("from").value, 10) || 1), n);
    let b = Math.min(Math.max(a, parseInt($("to").value, 10) || a), n);
    return { si, a, b, n };
  }

  function refreshPreview() {
    if (!Q) return;
    const { si, a, b, n } = currentRange();
    $("from").max = n; $("to").max = n;
    const pv = $("preview");
pv.style.fontFamily = S.font === "AALMAGHRIBI" ? '"WarshWeb", var(--mushaf)' : '"' + S.font + '", "WarshWeb", var(--mushaf)';
    pv.innerHTML = passageHtml(buildPassage(si, a, b));
    pv.style.textAlign = S.align === "center" ? "center" : "justify";
  }

  // ---------------------------------------------------------------- OOXML
  function rPr(k) {
    const isRef = k === "ref" || k === "bracket";
    const font = isRef ? sideFont(k) : isQuran(k) ? quranFont() : S.font;
    let size = isRef ? S.refSize : S.size;
    if (k === "title") size = Math.round(S.size * 1.15);
    const color = k === "ref" ? null : runColor(k);
    const f = esc(font);
    return "<w:rPr>" +
      '<w:rFonts w:ascii="' + f + '" w:hAnsi="' + f + '" w:cs="' + f + '" w:eastAsia="' + f + '"/>' +
      (k === "title" ? "<w:b/><w:bCs/>" : "") +
      (color ? '<w:color w:val="' + hex(color) + '"/>' : "") +
      '<w:sz w:val="' + Math.round(size * 2) + '"/><w:szCs w:val="' + Math.round(size * 2) + '"/>' +
      "<w:rtl/></w:rPr>";
  }
  function runXml(r) {
    return "<w:r>" + rPr(r.k) + '<w:t xml:space="preserve">' + esc(r.t) + "</w:t></w:r>";
  }
  function paraXml(bl, withPPr) {
    let pPr = "";
    if (withPPr) {
      const jc = bl.kind === "body" ? (S.align === "center" ? "center" : "both") : "center";
      pPr = '<w:pPr><w:bidi/><w:jc w:val="' + jc + '"/></w:pPr>';
    }
    return "<w:p>" + pPr + bl.runs.map(runXml).join("") + "</w:p>";
  }
  function ooxml(blocks) {
    const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let body;
    if (S.mode === "inline") {
      // one paragraph without properties so it merges into the host paragraph
      const runs = [].concat(...blocks.map((b, i) => (i < blocks.length - 1 ? b.runs.concat([{ t: " ", k: "text" }]) : b.runs)));
      body = paraXml({ kind: "body", runs }, false);
    } else {
      body = blocks.map((b) => paraXml(b, true)).join("");
    }
    return '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
      '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      "</Relationships></pkg:xmlData></pkg:part>" +
      '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>' +
      '<w:document xmlns:w="' + W + '"><w:body>' + body + "</w:body></w:document>" +
      "</pkg:xmlData></pkg:part></pkg:package>";
  }

  async function insertPassage(si, a, b, replace) {
    if (!inOffice) { status("افتح هذه الإضافة من داخل Word لإدراج النص.", "err"); return; }
    const blocks = buildPassage(si, a, b);
    const where = replace ? "Replace" : "After";
    const put = (xml) => Word.run(async (ctx) => {
      const r = ctx.document.getSelection().insertOoxml(xml, where);
      r.select("End");
      await ctx.sync();
    });
    const label = Q.surahs[si].n + " " + (a === b ? a : a + "-" + b);
    status("جارٍ الإدراج…");
    plainOnly = tintMissing();
    try {
      await put(ooxml(blocks));
      if (plainOnly) status("تم إدراج " + label + " دون تلوين: خطوط التشكيل الملوّن غير مثبتة. شغّل ملف التثبيت الجديد ثم أعد تشغيل Word.", "err");
      else status("تم إدراج " + label, "ok");
    } catch (e) {
      // Fallback: plain text with fonts applied
      try {
        await Word.run(async (ctx) => {
          const sel = ctx.document.getSelection();
          const flat = blocks.map((bl) => bl.runs.map((r) => r.t).join("")).join(S.mode === "inline" ? " " : "\n");
          const r = sel.insertText(flat, replace ? "Replace" : "After");
          r.font.name = quranFont(); r.font.size = S.size; r.font.color = S.textColor;
          r.select("End");
          await ctx.sync();
        });
        status("تم الإدراج (وضع مبسط).", "ok");
      } catch (e2) {
        status("تعذر الإدراج: " + (e2.message || e2), "err");
      }
    }
  }

  // ---------------------------------------------------------------- search
  function surahByName(name) {
    const k = norm(name.replace(/^سورة\s*/, ""));
    for (let i = 0; i < Q.surahs.length; i++) if (norm(Q.surahs[i].n) === k) return i;
    for (let i = 0; i < Q.surahs.length; i++) if (norm(Q.surahs[i].n).startsWith(k)) return i;
    return -1;
  }

  function parseRef(q) {
    q = q.trim().replace(/[٠-٩]/g, (d) => "٠١٢٣٤٥٦٧٨٩".indexOf(d));
    let m = q.match(/^(\d{1,3})\s*[:：\/.]\s*(\d{1,3})(?:\s*-\s*(\d{1,3}))?$/);
    let si = -1, a, b;
    if (m) { si = +m[1] - 1; a = +m[2]; b = m[3] ? +m[3] : a; }
    else {
      m = q.match(/^(?:سورة\s*)?([^\d:]+?)\s*[:\s]\s*(\d{1,3})(?:\s*-\s*(\d{1,3}))?$/);
      if (m) { si = surahByName(m[1]); a = +m[2]; b = m[3] ? +m[3] : a; }
    }
    if (si < 0 || si >= 114) return null;
    const n = Q.surahs[si].v.length;
    if (a < 1 || a > n) return null;
    return { si, a, b: Math.min(Math.max(a, b), n) };
  }

  function search(raw) {
    const q = raw.trim();
    if (!q) return [];
    const ref = parseRef(q);
    if (ref) return [ref];
    // strip verse numbers/brackets that may come with text copied from a document
    const cleaned = q.replace(/[0-9٠-٩()\[\]﴿﴾{}«»]/g, " ");
    const nq = norm(cleaned);
    if (nq.length < 2) return [];
    const out = [];
    // 1) exact phrase (may span several verses)
    INDEX.forEach((ix, si) => {
      let p = ix.text.indexOf(nq);
      while (p !== -1 && out.length < 300) {
        out.push({ si, a: verseAt(ix.starts, p), b: verseAt(ix.starts, p + nq.length - 1) });
        p = ix.text.indexOf(nq, p + 1);
      }
    });
    if (out.length) return dedupe(out);
    // 2) all words present in the same verse
    const words = cleaned.split(/\s+/).map(norm).filter((w) => w.length >= 2);
    if (words.length < 2) return [];
    Q.surahs.forEach((su, si) => {
      su.v.forEach((v, vi) => {
        if (out.length >= 300) return;
        const nv = norm(v);
        if (words.every((w) => nv.includes(w))) out.push({ si, a: vi + 1, b: vi + 1, loose: true });
      });
    });
    return out;
  }
  function dedupe(list) {
    const seen = new Set();
    return list.filter((r) => { const k = r.si + ":" + r.a + "-" + r.b; if (seen.has(k)) return false; seen.add(k); return true; });
  }

  let lastFromSelection = false;
  function showResults(list, fromSel) {
    lastFromSelection = !!fromSel;
    const box = $("results");
    $("count").textContent = list.length ? (list.length >= 300 ? "أكثر من 300 نتيجة – حدّد البحث أكثر" : list.length + " نتيجة") + (list[0] && list[0].loose ? " (تطابق تقريبي)" : "") : "لا توجد نتائج";
    box.innerHTML = list.slice(0, 100).map((r, i) => {
      const su = Q.surahs[r.si];
      const verses = [];
      for (let v = r.a; v <= r.b; v++) {
        const t = verseText(r.si, v);
        verses.push({ t: (S.tashkil === "none" ? stripTashkil(t) : t) + " ", k: "text" }, { t: "(" + v + ") ", k: "num" });
      }
      return '<div class="res" data-i="' + i + '">' +
        '<div class="ref-line"><span>' + esc(su.n) + " " + (r.a === r.b ? r.a : r.a + "-" + r.b) + "</span></div>" +
        '<div class="ayah" style="font-family:WarshWeb, var(--mushaf)">' + passageHtml([{ kind: "body", runs: verses }]) + "</div>" +
        '<div class="acts">' +
        '<button class="ghost" data-act="insert">إدراج</button>' +
        (fromSel ? '<button class="ghost" data-act="replace">استبدال التحديد</button>' : "") +
        '<button class="ghost" data-act="open">فتح في الإدراج</button>' +
        "</div></div>";
    }).join("");
    box._list = list;
  }

  async function searchSelection() {
    if (!inOffice) { status("هذه الميزة تعمل داخل Word فقط.", "err"); return; }
    try {
      let text = "";
      await Word.run(async (ctx) => {
        const sel = ctx.document.getSelection();
        sel.load("text");
        await ctx.sync();
        text = sel.text || "";
      });
      if (!text.trim()) { status("حدد نصاً في المستند أولاً.", "err"); return; }
      $("q").value = text.trim().slice(0, 400);
      showResults(search(text), true);
      status("");
    } catch (e) { status("تعذر قراءة التحديد: " + (e.message || e), "err"); }
  }

  // ---------------------------------------------------------------- UI wiring
  function switchTab(name) {
    document.querySelectorAll(".tab").forEach((t) => t.classList.toggle("active", t.dataset.tab === name));
    document.querySelectorAll(".panel").forEach((p) => p.classList.toggle("active", p.id === "tab-" + name));
  }

  function fillSettings() {
    ["font", "size", "refFont", "refSize", "brackets", "ref", "align", "textColor", "numColor", "basmalaColor", "tashkil", "tashkilTint"]
      .forEach((k) => { $("s-" + k).value = S[k]; });
    ["showNums", "basmala", "title", "showMarkers"].forEach((k) => { $("s-" + k).checked = !!S[k]; });
    document.querySelectorAll('input[name="s-mode"]').forEach((r) => { r.checked = r.value === S.mode; });
    syncTashkil();
  }
  function syncTashkil() {
    $("s-tashkilTint").disabled = S.tashkil !== "color";
    const list = $("results")._list;
    if (list) showResults(list, lastFromSelection);   // repaint open search results
  }
  function bindSettings() {
    const num = { size: 1, refSize: 1 };
    ["font", "size", "refFont", "refSize", "brackets", "ref", "align", "textColor", "numColor", "basmalaColor", "tashkil", "tashkilTint"].forEach((k) => {
      $("s-" + k).addEventListener("input", (e) => {
        S[k] = num[k] ? (parseFloat(e.target.value) || DEFAULTS[k]) : e.target.value; save(); refreshPreview();
        if (k === "tashkil" || k === "tashkilTint") syncTashkil();
      });
    });
    ["showNums", "basmala", "title", "showMarkers"].forEach((k) => {
      $("s-" + k).addEventListener("change", (e) => { S[k] = e.target.checked; save(); refreshPreview(); });
    });
    document.querySelectorAll('input[name="s-mode"]').forEach((r) =>
      r.addEventListener("change", (e) => { if (e.target.checked) { S.mode = e.target.value; save(); refreshPreview(); } }));
    $("reset").addEventListener("click", () => { S = Object.assign({}, DEFAULTS); save(); fillSettings(); refreshPreview(); status("تمت استعادة الإعدادات الافتراضية.", "ok"); });
  }

  function init() {
    document.querySelectorAll(".tab").forEach((t) => t.addEventListener("click", () => switchTab(t.dataset.tab)));
    const sel = $("surah");
    sel.innerHTML = Q.surahs.map((s, i) => '<option value="' + i + '">' + (i + 1) + ". " + esc(s.n) + " (" + s.v.length + ")</option>").join("");
    sel.addEventListener("change", () => { $("from").value = 1; $("to").value = 1; refreshPreview(); });
    $("from").addEventListener("input", () => {
      if ((parseInt($("to").value, 10) || 0) < (parseInt($("from").value, 10) || 1)) $("to").value = $("from").value;
      refreshPreview();
    });
    $("to").addEventListener("input", refreshPreview);
    $("whole").addEventListener("click", () => { const { n } = currentRange(); $("from").value = 1; $("to").value = n; refreshPreview(); });
    $("one").addEventListener("click", () => { $("to").value = $("from").value; refreshPreview(); });
    $("insertBtn").addEventListener("click", () => { const { si, a, b } = currentRange(); insertPassage(si, a, b, false); });

    const run = () => showResults(search($("q").value), false);
    $("go").addEventListener("click", run);
    $("q").addEventListener("keydown", (e) => { if (e.key === "Enter") run(); });
    $("fromSel").addEventListener("click", searchSelection);
    $("results").addEventListener("click", (e) => {
      const btn = e.target.closest("button"); if (!btn) return;
      const card = btn.closest(".res"); const r = $("results")._list[+card.dataset.i];
      if (btn.dataset.act === "insert") insertPassage(r.si, r.a, r.b, false);
      if (btn.dataset.act === "replace") insertPassage(r.si, r.a, r.b, true);
      if (btn.dataset.act === "open") {
        $("surah").value = r.si; $("from").value = r.a; $("to").value = r.b; refreshPreview(); switchTab("insert");
      }
    });

    fillSettings(); bindSettings(); refreshPreview();
    status(inOffice ? "جاهز – " + Q.surahs.reduce((n, s) => n + s.v.length, 0) + " آية" : "وضع المعاينة (خارج Word)");
  }

  async function start() {
    try {
      const res = await fetch("data/warsh.json");
      Q = await res.json();
      buildIndex();
      init();
    } catch (e) { status("تعذر تحميل بيانات المصحف: " + (e.message || e), "err"); }
  }

  // expose for tests
  window.__warsh = { stripTashkil, passageHtml, get Q() { return Q; }, norm, search, buildPassage, ooxml, get S() { return S; } };

  if (window.Office && Office.onReady) {
    Office.onReady((info) => { inOffice = info && info.host === Office.HostType.Word; start(); });
  } else {
    document.addEventListener("DOMContentLoaded", start);
  }
})();
