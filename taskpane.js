/* global Office, Word, math, CalcEngine, CalcTemplates */
"use strict";

const TAG = "aptozcalc";
const ERR_COLOR = "#B00020";
const engine = CalcEngine(math);

const settings = { sigFigs: 4, showSteps: true, decimalComma: false, color: "#1F4E9E", auto: false };
let busy = false;
let lastText = null;
let pending = false;
let lastOut = null;

const $ = (id) => document.getElementById(id);
const setStatus = (s) => { $("status").textContent = s; };

Office.onReady((info) => {
  if (info.host !== Office.HostType.Word) { setStatus("Open this add-in in Word."); return; }
  if (!Office.context.requirements.isSetSupported("WordApi", "1.3")) {
    setStatus("This version of Word is too old (needs WordApi 1.3).");
    return;
  }
  loadSettings();
  wireUi();
  recalc();
  setInterval(autoTick, 1000);
});

// ---------------- settings ----------------
function loadSettings() {
  const s = Office.context.document.settings.get("aptozCalc");
  if (s) Object.assign(settings, s);
  $("numSig").value = settings.sigFigs;
  $("chkSteps").checked = settings.showSteps;
  $("chkComma").checked = settings.decimalComma;
  $("colResult").value = settings.color;
  $("chkAuto").checked = settings.auto;
}
function saveSettings() {
  Office.context.document.settings.set("aptozCalc", settings);
  Office.context.document.settings.saveAsync(() => {});
}

// ---------------- UI ----------------
function wireUi() {
  $("btnRecalc").onclick = () => recalc();
  $("chkAuto").onchange = (e) => { settings.auto = e.target.checked; saveSettings(); if (settings.auto) recalc(); };
  $("numSig").onchange = (e) => { settings.sigFigs = Math.min(10, Math.max(2, parseInt(e.target.value, 10) || 4)); saveSettings(); recalc(true); };
  $("chkSteps").onchange = (e) => { settings.showSteps = e.target.checked; saveSettings(); recalc(true); };
  $("chkComma").onchange = (e) => { settings.decimalComma = e.target.checked; saveSettings(); recalc(true); };
  $("colResult").onchange = (e) => { settings.color = e.target.value; saveSettings(); recalc(true); };
  $("btnUnlink").onclick = unlinkAll;

  const sel = $("selTemplate");
  for (const t of CalcTemplates) {
    const o = document.createElement("option");
    o.value = t.id; o.textContent = t.title;
    sel.appendChild(o);
  }
  $("btnInsert").onclick = () => insertTemplate(sel.value);
}

function unitFromTag(tag) {
  const i = tag.indexOf("|");
  if (i < 0) return null;
  try { return decodeURIComponent(tag.slice(i + 1)) || null; } catch (e) { return null; }
}

// ---------------- core: recalculate the document ----------------
async function recalc(recolor) {
  if (busy) return;
  busy = true;
  setStatus("Calculating…");
  try {
    await Word.run(async (ctx) => {
      const paras = ctx.document.body.paragraphs;
      paras.load("items/text");
      await ctx.sync();
      const items = paras.items;

      // find our result fields, only in paragraphs that could hold a calc
      const ccs = new Array(items.length).fill(null);
      const cand = [];
      items.forEach((p, i) => {
        if (/[=?]/.test(p.text)) {
          const c = p.contentControls;
          c.load("items/tag,items/text");
          cand.push([i, c]);
        }
      });
      if (cand.length) await ctx.sync();
      for (const [i, c] of cand) {
        const cc = c.items.find((x) => x.tag && x.tag.indexOf(TAG) === 0);
        if (cc) ccs[i] = cc;
      }

      const lines = items.map((p, i) => {
        const cc = ccs[i];
        if (!cc) return { text: p.text };
        const idx = p.text.lastIndexOf(cc.text);
        return { text: idx >= 0 ? p.text.slice(0, idx) : p.text, hasResult: true, targetUnit: unitFromTag(cc.tag) };
      });

      const out = engine.run(lines, settings);
      lastOut = out;

      // update existing fields; queue the new ones
      const toCreate = [];
      out.results.forEach((r, i) => {
        if (!r.output) return;
        const color = r.kind === "error" ? ERR_COLOR : settings.color;
        const cc = ccs[i];
        if (cc) {
          if (cc.text !== r.output) { cc.insertText(r.output, "Replace"); cc.font.color = color; }
          else if (recolor) cc.font.color = color;
        } else if (r.marker) {
          const s = items[i].search("?", { matchCase: true });
          s.load("items");
          toCreate.push({ i, s, r, color });
        }
      });
      await ctx.sync();

      for (const c of toCreate) {
        if (!c.s.items.length) continue;
        const q = c.s.items[c.s.items.length - 1];
        const range = q.expandTo(items[c.i].getRange("Content").getRange("End"));
        const cc = range.insertContentControl();
        cc.tag = c.r.targetUnit ? `${TAG}|${encodeURIComponent(c.r.targetUnit)}` : TAG;
        cc.title = "Calc result";
        cc.appearance = "BoundingBox";
        cc.insertText(c.r.output, "Replace");
        cc.font.color = c.color;
      }
      await ctx.sync();

      const body = ctx.document.body;
      body.load("text");
      await ctx.sync();
      lastText = body.text;
      pending = false;

      renderPanels(out, items.map((p) => p.text));
    });
  } catch (e) {
    setStatus("Error: " + (e && e.message ? e.message : e));
    console.error(e);
  } finally {
    busy = false;
  }
}

// Auto mode: recalculate once the text has been unchanged for ~1 s
async function autoTick() {
  if (!settings.auto || busy) return;
  try {
    let changedAndSettled = false;
    await Word.run(async (ctx) => {
      const b = ctx.document.body;
      b.load("text");
      await ctx.sync();
      if (lastText === null) { lastText = b.text; return; }
      if (b.text !== lastText) { lastText = b.text; pending = true; return; }
      if (pending) changedAndSettled = true;
    });
    if (changedAndSettled) await recalc();
  } catch (e) { /* document busy; try next tick */ }
}

// ---------------- side panels ----------------
function renderPanels(out, texts) {
  const issues = [];
  out.results.forEach((r, i) => {
    if (r.kind === "error") issues.push({ i, cls: "err", msg: r.error });
    if (r.warning) issues.push({ i, cls: "warn", msg: r.warning });
  });
  const ul = $("issues");
  ul.innerHTML = "";
  if (!issues.length) ul.innerHTML = '<li class="muted">No issues.</li>';
  for (const it of issues) {
    const li = document.createElement("li");
    li.className = it.cls;
    li.textContent = it.msg;
    const src = document.createElement("span");
    src.className = "src";
    src.textContent = texts[it.i].trim();
    li.appendChild(src);
    li.onclick = () => selectParagraph(it.i);
    ul.appendChild(li);
  }
  $("issueCount").textContent = issues.length;
  $("issueCount").className = "badge" + (issues.some((x) => x.cls === "err") ? " bad" : "");

  // variables: last definition wins, listed in document order
  const lastDef = new Map();
  out.results.forEach((r, i) => { if (r.name) lastDef.set(r.name, i); });
  const tb = $("vars").querySelector("tbody");
  tb.innerHTML = "";
  for (const [name, i] of lastDef) {
    const tr = document.createElement("tr");
    const td1 = document.createElement("td");
    const td2 = document.createElement("td");
    td1.textContent = name;
    let shown;
    try { shown = out.display(out.scope[name], name); } catch (e) { shown = "?"; }
    td2.textContent = shown;
    tr.append(td1, td2);
    tr.onclick = () => selectParagraph(i);
    tb.appendChild(tr);
  }
  $("varCount").textContent = lastDef.size;

  const nRes = out.results.filter((r) => r.kind === "result").length;
  const t = new Date();
  setStatus(`${nRes} results · ${issues.length} issues · ${t.toTimeString().slice(0, 5)}`);
}

async function selectParagraph(i) {
  await Word.run(async (ctx) => {
    const paras = ctx.document.body.paragraphs;
    paras.load("items");
    await ctx.sync();
    if (paras.items[i]) paras.items[i].select();
    await ctx.sync();
  });
}

// ---------------- templates ----------------
async function insertTemplate(id) {
  const t = CalcTemplates.find((x) => x.id === id);
  if (!t) return;
  await Word.run(async (ctx) => {
    let p = ctx.document.getSelection().paragraphs.getLast();
    p = p.insertParagraph(t.title, "After");
    try { p.styleBuiltIn = "Heading3"; } catch (e) { p.font.bold = true; }
    for (const line of t.lines) {
      p = p.insertParagraph(line, "After");
      try { p.styleBuiltIn = "Normal"; } catch (e) { /* keep */ }
    }
    p.select("End");
    await ctx.sync();
  });
  await recalc();
}

// ---------------- unlink ----------------
async function unlinkAll() {
  await Word.run(async (ctx) => {
    const ccs = ctx.document.body.contentControls;
    ccs.load("items/tag");
    await ctx.sync();
    let n = 0;
    for (const cc of ccs.items) if (cc.tag && cc.tag.indexOf(TAG) === 0) { cc.delete(true); n++; }
    await ctx.sync();
    setStatus(`${n} results unlinked (now plain text).`);
  });
}
