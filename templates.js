/* Formula templates inserted at the cursor. Edit the input values after inserting. */
(function (root) {
  const T = [
    {
      id: "ss-udl", title: "Simply supported beam – uniform load",
      lines: [
        "Span: L = 1000 mm",
        "Line load: w = 2 N/mm",
        "Elastic modulus: E = 71 GPa",
        "Second moment of area: I = 50000 mm⁴",
        "Max bending moment (midspan): M_max = w·L²/8 = ? N·m",
        "Max shear (supports): V_max = w·L/2 = ?",
        "Max deflection (midspan): δ_max = 5·w·L⁴/(384·E·I) = ? mm",
      ],
    },
    {
      id: "ss-point", title: "Simply supported beam – central point load",
      lines: [
        "Span: L = 1000 mm",
        "Point load: P = 2 kN",
        "Elastic modulus: E = 71 GPa",
        "Second moment of area: I = 50000 mm⁴",
        "Max bending moment (midspan): M_max = P·L/4 = ? N·m",
        "Max shear: V_max = P/2 = ?",
        "Max deflection (midspan): δ_max = P·L³/(48·E·I) = ? mm",
      ],
    },
    {
      id: "cant-point", title: "Cantilever – end point load",
      lines: [
        "Length: L = 500 mm",
        "End load: P = 1 kN",
        "Elastic modulus: E = 71 GPa",
        "Second moment of area: I = 50000 mm⁴",
        "Root bending moment: M_max = P·L = ? N·m",
        "Root shear: V_max = P = ?",
        "Tip deflection: δ_max = P·L³/(3·E·I) = ? mm",
        "Tip slope: θ_tip = P·L²/(2·E·I) = ? deg",
      ],
    },
    {
      id: "cant-udl", title: "Cantilever – uniform load",
      lines: [
        "Length: L = 500 mm",
        "Line load: w = 2 N/mm",
        "Elastic modulus: E = 71 GPa",
        "Second moment of area: I = 50000 mm⁴",
        "Root bending moment: M_max = w·L²/2 = ? N·m",
        "Root shear: V_max = w·L = ?",
        "Tip deflection: δ_max = w·L⁴/(8·E·I) = ? mm",
      ],
    },
    {
      id: "fixed-udl", title: "Fixed–fixed beam – uniform load",
      lines: [
        "Span: L = 1000 mm",
        "Line load: w = 2 N/mm",
        "Elastic modulus: E = 71 GPa",
        "Second moment of area: I = 50000 mm⁴",
        "End moment: M_end = w·L²/12 = ? N·m",
        "Midspan moment: M_mid = w·L²/24 = ? N·m",
        "Max deflection (midspan): δ_max = w·L⁴/(384·E·I) = ? mm",
      ],
    },
    {
      id: "rect-section", title: "Rectangular section – bending and shear stress",
      lines: [
        "Width: b = 20 mm",
        "Depth: h = 40 mm",
        "Bending moment: M = 150 N·m",
        "Shear force: V = 3 kN",
        "Area: A = b·h = ?",
        "Second moment of area: I = b·h³/12 = ?",
        "Extreme fibre distance: c = h/2",
        "Bending stress: σ_b = M·c/I = ? MPa",
        "Max shear stress: τ_max = 1.5·V/A = ? MPa",
      ],
    },
    {
      id: "euler", title: "Column buckling – Euler",
      lines: [
        "Length: L = 800 mm",
        "Effective length factor: K = 1",
        "Elastic modulus: E = 71 GPa",
        "Second moment of area: I = 20000 mm⁴",
        "Area: A = 300 mm²",
        "Critical load: P_cr = π²·E·I/(K·L)² = ? kN",
        "Critical stress: σ_cr = P_cr/A = ? MPa",
      ],
    },
    {
      id: "ms", title: "Margin of safety",
      lines: [
        "Allowable stress: F_allow = 420 MPa",
        "Applied (limit) stress: f_limit = 210 MPa",
        "Ultimate factor: FS = 1.5",
        "Margin of safety: MS = F_allow/(FS·f_limit) - 1 = ?",
        "Check: MS ≥ 0 ?",
      ],
    },
  ];
  if (typeof module === "object" && module.exports) module.exports = T;
  else root.CalcTemplates = T;
})(typeof self !== "undefined" ? self : this);
