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
    showNums: true,
    numColor: "#c00000",
    basmala: true,
    basmalaColor: "#c00000",
    title: false,
    showMarkers: true,
    brackets: "none",
    ref: "none",
    refFont: "Traditional Arabic",
    refSize: 16,
    mode: "paragraph",
    align: "both",
  };
  const KEY = "warsh-word-settings-v1";
  let S = load();

  function load() {
    try { return Object.assign({}, DEFAULTS, JSON.parse(localStorage.getItem(KEY) || "{}")); }
    catch (e) { return Object.assign({}, DEFAULTS); }
  }
  function save() { try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) { /* ignore */ } }

  const BRACKETS = { none: ["", ""], ornate: ["﴿", "﴾"], guillemets: ["«", "»"], braces: ["{", "}"] };
  // Hizb / quarter markers used in this mushaf's encoding
  const MARKERS = /[®©¥¤]\s*/g;
  const BASMALA = "بِسْمِ ۱للَّهِ ۱لرَّحْمَـٰنِ ۱لرَّحِيمِ";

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
      .replace(/ﻟ﮲/g, "لذي")          // ligature used for الذي
      .normalize("NFKC")
      .replace(/ڤ/g, "ل").replace(/ژ/g, "ك").replace(/چ/g, "لا").replace(/ڦ/g, "ف")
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
    return blocks;
  }

  // ---------------------------------------------------------------- preview
  function passageHtml(blocks) {
    return blocks.map((bl) => {
      const inner = bl.runs.map((r) => {
        const cls = { num: "num", bracket: "br", ref: "ref", basmala: "bsm-i", title: "" }[r.k] || "";
        let style = "";
        if (r.k === "text") style = "color:" + S.textColor;
        if (r.k === "num") style = "color:" + S.numColor;
        if (r.k === "basmala") style = "color:" + S.basmalaColor;
        return '<span class="' + cls + '" style="' + style + '">' + esc(r.t) + "</span>";
      }).join("");
      if (bl.kind === "title") return '<span class="ttl">' + inner + "</span>";
      if (bl.kind === "basmala") return '<span class="bsm">' + inner + "</span>";
      return "<span>" + inner + "</span>";
    }).join("");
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
    pv.style.fontFamily = '"' + S.font + '", ' + getComputedStyle(document.documentElement).getPropertyValue("--mushaf");
    pv.innerHTML = passageHtml(buildPassage(si, a, b));
    pv.style.textAlign = S.align === "center" ? "center" : "justify";
  }

  // ---------------------------------------------------------------- OOXML
  function rPr(k) {
    const isRef = k === "ref" || k === "bracket";
    const font = isRef ? S.refFont : S.font;
    let size = isRef ? S.refSize : S.size;
    if (k === "title") size = Math.round(S.size * 1.15);
    const color = k === "num" ? S.numColor : k === "basmala" ? S.basmalaColor : k === "ref" ? null : S.textColor;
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
    const xml = ooxml(blocks);
    try {
      await Word.run(async (ctx) => {
        const sel = ctx.document.getSelection();
        const r = sel.insertOoxml(xml, replace ? "Replace" : "After");
        r.select("End");
        await ctx.sync();
      });
      status("تم إدراج " + Q.surahs[si].n + " " + (a === b ? a : a + "-" + b), "ok");
    } catch (e) {
      // Fallback: plain text with fonts applied
      try {
        await Word.run(async (ctx) => {
          const sel = ctx.document.getSelection();
          const flat = blocks.map((bl) => bl.runs.map((r) => r.t).join("")).join(S.mode === "inline" ? " " : "\n");
          const r = sel.insertText(flat, replace ? "Replace" : "After");
          r.font.name = S.font; r.font.size = S.size; r.font.color = S.textColor;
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
      for (let v = r.a; v <= r.b; v++) verses.push(esc(verseText(r.si, v)) + ' <span class="num">(' + v + ")</span>");
      return '<div class="res" data-i="' + i + '">' +
        '<div class="ref-line"><span>' + esc(su.n) + " " + (r.a === r.b ? r.a : r.a + "-" + r.b) + "</span></div>" +
        '<div class="ayah" style="font-family:\'' + esc(S.font) + '\', var(--mushaf)">' + verses.join(" ") + "</div>" +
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
    ["font", "size", "refFont", "refSize", "brackets", "ref", "align", "textColor", "numColor", "basmalaColor"]
      .forEach((k) => { $("s-" + k).value = S[k]; });
    ["showNums", "basmala", "title", "showMarkers"].forEach((k) => { $("s-" + k).checked = !!S[k]; });
    document.querySelectorAll('input[name="s-mode"]').forEach((r) => { r.checked = r.value === S.mode; });
  }
  function bindSettings() {
    const num = { size: 1, refSize: 1 };
    ["font", "size", "refFont", "refSize", "brackets", "ref", "align", "textColor", "numColor", "basmalaColor"].forEach((k) => {
      $("s-" + k).addEventListener("input", (e) => {
        S[k] = num[k] ? (parseFloat(e.target.value) || DEFAULTS[k]) : e.target.value; save(); refreshPreview();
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
  window.__warsh = { norm, search, buildPassage, ooxml, get S() { return S; } };

  if (window.Office && Office.onReady) {
    Office.onReady((info) => { inOffice = info && info.host === Office.HostType.Word; start(); });
  } else {
    document.addEventListener("DOMContentLoaded", start);
  }
})();
