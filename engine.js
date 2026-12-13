/*
 * Calc engine for the Word add-in.
 * Pure JS (no Office dependency) so it can be unit-tested in Node.
 * Requires math.js (global `math` in the browser, or passed in).
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory;
  else root.CalcEngine = factory;
})(typeof self !== "undefined" ? self : this, function (math) {
  "use strict";

  // ---------- extra units ----------
  const extraUnits = {
    ksi: "1000 psi",
    msi: "1000000 psi",
    kipf: "1 kip",
    tonf: "9.80665 kN",
    kgf: "9.80665 N",
  };
  for (const [name, def] of Object.entries(extraUnits)) {
    try { math.unit("1 " + name); } catch (e) {
      try { math.createUnit(name, def); } catch (e2) { /* ignore */ }
    }
  }

  // Units that are risky to shadow with a variable of the same name
  const SHADOW_WARN = new Set(["m", "mm", "cm", "km", "N", "kN", "MN", "s", "g", "kg",
    "Pa", "kPa", "MPa", "GPa", "ft", "inch", "lb", "lbf", "psi", "kip", "ksi", "deg", "rad"]);

  // ---------- text normalisation (Word-friendly input -> math.js syntax) ----------
  const SUP = { "⁰": "0", "¹": "1", "²": "2", "³": "3", "⁴": "4", "⁵": "5", "⁶": "6", "⁷": "7", "⁸": "8", "⁹": "9", "⁻": "-" };

  function normalize(src, opts) {
    let s = src;
    s = s.replace(/[   ]/g, " ");         // nbsp, thin spaces
    s = s.replace(/[−–—]/g, "-");          // minus, en/em dash
    s = s.replace(/[×·⋅∙•]/g, "*"); // × · ⋅ ∙ •
    s = s.replace(/÷/g, "/");                         // ÷
    s = s.replace(/≤/g, "<=").replace(/≥/g, ">=").replace(/≠/g, "!=");
    s = s.replace(/π/g, " pi ");
    s = s.replace(/°/g, " deg");
    s = s.replace(/[⁰¹²³⁴⁵⁶⁷⁸⁹⁻]+/g, (m) => "^" + (m.length > 1 ? "(" : "") + [...m].map((c) => SUP[c]).join("") + (m.length > 1 ? ")" : ""));
    s = s.replace(/√\s*\(/g, "sqrt(");
    s = s.replace(/√\s*([\p{L}_][\p{L}\p{N}_]*|\d+(?:\.\d+)?)/gu, "sqrt($1)");
    s = s.replace(/(\d\s*)[μµ](?=[a-zA-Z])/g, "$1u");      // 5 μm -> 5 um
    s = s.replace(/\bin\b/g, "inch");                      // 'in' is a math.js keyword
    s = s.replace(/[“”]/g, '"');
    if (opts && opts.decimalComma) s = s.replace(/(\d),(\d)/g, "$1.$2");
    s = s.replace(/;/g, ",");                              // ; always works as argument separator
    return s;
  }

  // ---------- pretty output ----------
  const TO_SUP = { "0": "⁰", "1": "¹", "2": "²", "3": "³", "4": "⁴", "5": "⁵", "6": "⁶", "7": "⁷", "8": "⁸", "9": "⁹", "-": "⁻" };

  function prettyUnitString(u) {
    // "kN m^2 / mm^3" -> "kN·m²/mm³"
    return u
      .replace(/\^\(?(-?\d+)\)?/g, (_, d) => [...d].map((c) => TO_SUP[c]).join(""))
      .replace(/\s*\/\s*/g, "/")
      .replace(/\binch\b/g, "in")
      .replace(/ (?=[A-Za-zµμ])/g, "·");
  }

  function prettyExpr(s) {
    return s
      .replace(/\s*\*\s*/g, "·")
      .replace(/\s*\^\s*(\d+)/g, (_, d) => [...d].map((c) => TO_SUP[c]).join(""))
      .replace(/\bsqrt\(/g, "√(")
      .replace(/\bpi\b/g, "π")
      .replace(/\binch\b/g, "in")
      .replace(/\s*\/\s*/g, "/")
      .replace(/\s*<=\s*/g, " ≤ ").replace(/\s*>=\s*/g, " ≥ ")
      .replace(/\(\(([^()]*)\)\)/g, "($1)");
  }

  function fmtNumber(x, opts) {
    const p = opts.sigFigs || 4;
    let s;
    if (x === 0) s = "0";
    else {
      const ax = Math.abs(x);
      if (ax >= 1e-3 && ax < 1e7) s = math.format(x, { notation: "fixed", precision: Math.max(0, p - 1 - Math.floor(Math.log10(ax))) });
      else s = math.format(x, { notation: "exponential", precision: p });
      if (s.includes(".") && !s.includes("e")) s = s.replace(/\.?0+$/, "");
      if (s.includes("e")) {
        const [mant, ex] = s.split("e");
        s = mant.replace(/\.?0+$/, "") + "×10" + [...String(parseInt(ex, 10))].map((c) => TO_SUP[c]).join("");
      }
    }
    if (opts.decimalComma) s = s.replace(".", ",");
    return s;
  }

  // ---------- preferred units (avoid kJ for moments, psi for N/mm², …) ----------
  const FORCE_UNITS = ["N", "kN", "MN", "lbf", "kip", "kipf", "kgf", "tonf"];
  const LENGTH_UNITS = ["mm", "cm", "m", "km", "inch", "ft", "um"];
  const NAMED_STRESS = { "N/mm^2": "MPa", "kN/mm^2": "GPa", "kN/m^2": "kPa", "N/m^2": "Pa", "MN/m^2": "MPa", "lbf/inch^2": "psi", "kip/inch^2": "ksi", "lbf/ft^2": "lbf/ft^2" };

  function collectUnits(value, out) {
    if (value && value.units) for (const u of value.units) out.push(u.prefix.name + u.unit.name);
  }

  function preferredUnits(force, length) {
    const F = force, L = length;
    const stress = NAMED_STRESS[`${F}/${L}^2`] || `${F}/${L}^2`;
    return [F, L, `${L}^2`, `${L}^3`, `${L}^4`, `${F} ${L}`, `${F}/${L}`, stress, `${F}/${L}^3`, `${F} ${L}^2`];
  }

  function formatValue(v, opts, hint) {
    if (typeof v === "boolean") return v ? "✓ OK" : "✗ NOT OK";
    if (typeof v === "number") {
      const t = opts.targetUnit && normalize(opts.targetUnit, opts).trim();
      if (!t) return fmtNumber(v, opts);
      if (t === "%") return fmtNumber(v * 100, opts) + " %";
      // dimensionless angle (rad) -> deg etc.
      let u;
      try { u = math.unit(v, "rad").to(t); } catch (e) { throw new Error(`Result has no unit, so it can't be shown in ${opts.targetUnit}`); }
      return fmtNumber(u.toNumber(), opts) + " " + prettyUnitString(u.formatUnits());
    }
    if (math.isUnit(v)) {
      let u = v;
      if (opts.targetUnit) {
        u = v.to(normalize(opts.targetUnit, opts));
      } else if (!v.fixPrefix || v.units.length > 1) {
        // choose from the force/length units seen in the inputs
        const F = (hint && hint.force) || "N";
        const L = (hint && hint.length) || "m";
        let chosen = null;
        for (const cand of preferredUnits(F, L)) {
          try { if (v.equalBase(math.unit(cand))) { chosen = cand; break; } } catch (e) { /* ignore */ }
        }
        if (chosen) u = v.to(chosen);
        else if (v.units.length > 1) u = v.simplify();
      }
      const num = u.toNumber();
      const unitStr = u.formatUnits();
      return fmtNumber(num, opts) + (unitStr ? " " + prettyUnitString(unitStr) : "");
    }
    if (math.isMatrix(v) || Array.isArray(v)) return math.format(v, { precision: opts.sigFigs || 4 });
    if (typeof v === "function") return "ƒ";
    return String(v);
  }

  // ---------- step display: substitute variable values into the expression ----------
  function substituted(node, scope, opts) {
    let used = false;
    const str = node.toString({
      handler: (n) => {
        if (n.type === "SymbolNode" && Object.prototype.hasOwnProperty.call(scope, n.name)) {
          const val = scope[n.name];
          if (typeof val === "function") return undefined;
          used = true;
          const lit = scope.__lit && scope.__lit[n.name];
          const f = lit || formatValue(val, Object.assign({}, opts, { targetUnit: null }), scope.__hints && scope.__hints[n.name]);
          return (math.isUnit(val) || (typeof val === "number" && val < 0) || f.includes("×")) ? "(" + f + ")" : f;
        }
        return undefined;
      },
      parenthesis: "keep",
    });
    return used ? prettyExpr(str) : null;
  }

  // ---------- line parsing ----------
  const DEF_RE = /^\s*([\p{L}_][\p{L}\p{N}_']*)\s*=(?![=])\s*(.+?)\s*$/u;
  const MARK_EQ_RE = /=\s*\?\s*([^=?]*)$/;     // "… = ?"  or  "… = ? kN·m"
  const MARK_CHECK_RE = /\s\?\s*$/;            // "σ ≤ σ_allow ?"

  function stripLabel(s) {
    // "Span: L = 6 m"  -> "L = 6 m"
    const m = s.match(/^[^=?]*?:\s+(.*)$/);
    return m ? m[1] : s;
  }

  /**
   * Detect a calc marker in a line that has no result yet.
   * Returns { expr, targetUnit, markerText } or null.
   */
  function findMarker(text) {
    let m = text.match(MARK_EQ_RE);
    if (m) return { expr: text.slice(0, m.index), targetUnit: m[1].trim() || null, markerText: text.slice(text.lastIndexOf("?")) };
    m = text.match(MARK_CHECK_RE);
    if (m) return { expr: text.slice(0, m.index), targetUnit: null, markerText: text.slice(text.lastIndexOf("?")), check: true };
    return null;
  }

  function trackHints(value, exprUnits) {
    const units = [];
    collectUnits(value, units);
    for (const u of exprUnits) units.push(u);
    const h = {};
    for (const u of units) {
      if (!h.force && FORCE_UNITS.includes(u)) h.force = u;
      if (!h.length && LENGTH_UNITS.includes(u)) h.length = u;
    }
    return h;
  }

  function unitsInNode(node) {
    const out = [];
    node.traverse((n) => {
      if (n.type === "SymbolNode") out.push(n.name);
    });
    return out;
  }

  function mergeHints(...hs) {
    const r = {};
    for (const h of hs) if (h) { if (!r.force && h.force) r.force = h.force; if (!r.length && h.length) r.length = h.length; }
    return r;
  }

  /**
   * Evaluate a list of lines in order.
   * lines: [{ text, resultText?, targetUnit? }]
   *   text       – the paragraph text *without* the managed result (or with "= ?" marker)
   *   hasResult  – true if the line already has a managed result field
   * Returns [{ kind, name?, output?, error?, warning?, marker? }]
   */
  function run(lines, opts) {
    opts = Object.assign({ sigFigs: 4, decimalComma: false, showSteps: true }, opts || {});
    const scope = {};
    Object.defineProperty(scope, "__hints", { value: {}, enumerable: false });
    Object.defineProperty(scope, "__lit", { value: {}, enumerable: false });
    const results = [];

    for (const line of lines) {
      const r = { kind: "text" };
      results.push(r);
      let text = line.text || "";
      if (!text.trim()) continue;

      let targetUnit = line.targetUnit || null;
      let wantsResult = !!line.hasResult;
      if (!wantsResult) {
        const mk = findMarker(text);
        if (mk) { wantsResult = true; text = mk.expr; targetUnit = mk.targetUnit; r.marker = mk.markerText; r.check = !!mk.check; }
      } else {
        text = text.replace(/=\s*$/, "");
      }
      text = stripLabel(text.trim());
      if (!text) continue;

      let name = null, rhs = text;
      const dm = text.match(DEF_RE);
      if (dm) { name = dm[1]; rhs = dm[2]; }

      let node, value;
      try {
        node = math.parse(normalize(rhs, opts));
        value = node.compile().evaluate(scope);
      } catch (e) {
        if (r.check) { delete r.marker; continue; }   // prose question like "Is this OK ?"
        if (wantsResult) { r.kind = "error"; r.error = cleanError(e); r.output = "⚠ " + r.error; }
        continue; // ordinary prose that merely contains "=" is ignored
      }
      if (value === undefined || (value && value.type === "ResultSet")) continue;

      const hint = mergeHints(trackHints(value, unitsInNode(node)), ...unitsInNode(node).map((n) => scope.__hints[n]));
      if (name) {
        scope[name] = value;
        scope.__hints[name] = hint;
        // a plain literal ("70 GPa") is shown as typed in later substitution steps
        const refsVars = unitsInNode(node).some((n) => Object.prototype.hasOwnProperty.call(scope, n) || typeof math[n] === "function");
        if (!refsVars) scope.__lit[name] = rhs.trim();   // shown exactly as typed
        else delete scope.__lit[name];
        r.name = name;
        if (SHADOW_WARN.has(name)) r.warning = `Variable "${name}" hides the unit ${name}; later "5 ${name}" will use the variable.`;
      }
      r.kind = wantsResult ? "result" : (name ? "definition" : "text");
      r.value = value;
      if (wantsResult) {
        try {
          const out = formatValue(value, Object.assign({}, opts, { targetUnit }), hint);
          let steps = opts.showSteps && typeof value !== "boolean" && node.type !== "SymbolNode" ? substituted(node, scope, opts) : null;
          if (steps === out) steps = null;
          if (name) scope.__lit[name] = out;   // later steps show the value as displayed here
          r.output = steps ? `${steps} = ${out}` : out;
          r.targetUnit = targetUnit;
        } catch (e) {
          r.kind = "error"; r.error = cleanError(e); r.output = "⚠ " + r.error;
        }
      }
    }
    return { results, scope, display: (v, n) => scope.__lit[n] || formatValue(v, opts, scope.__hints[n]) };
  }

  function cleanError(e) {
    let m = String(e && e.message ? e.message : e);
    m = m.replace(/^Error: /, "");
    m = m.replace(/Undefined symbol (\S+)/, "Unknown variable or unit: $1");
    m = m.replace(/Units do not match/, "Units don't match");
    return m.length > 90 ? m.slice(0, 87) + "…" : m;
  }

  return { run, normalize, formatValue, findMarker, prettyExpr };
});
