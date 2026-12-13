# Aptoz Calc – Word add-in

Engineering calculations with units, variables, auto-recalculation, functions and beam-formula templates, directly in Word documents.

```
Span: L = 6 m
w = 5 kN/m
E = 70 GPa
I = 8.5×10⁶ mm⁴
M_max = w·L²/8 = ?           →  M_max = w·L²/8 = (5 kN/m)·(6 m)²/8 = 22.5 kN·m
δ = 5·w·L⁴/(384·E·I) = ? mm  →  … = 141.8 mm
δ ≤ 150 mm ?                 →  δ ≤ 150 mm ✓ OK
```

## Files

| File | Purpose |
|---|---|
| `manifest.xml` | Tells Word where the add-in lives. Edit `YOUR-HOST` before installing. |
| `taskpane.html / .css / .js` | The side panel and the Word integration (Office.js, WordApi 1.3). |
| `engine.js` | The calculation engine (parsing, units, formatting). No Word dependency. |
| `templates.js` | Formula templates: beams, sections, Euler buckling, margin of safety. Add your own here. |
| `vendor/math.js` | math.js 15.3 (Apache-2.0), bundled locally so the add-in makes no CDN calls apart from Microsoft's office.js. |
| `assets/` | Icons. |

## 1. Host the folder over HTTPS

Office add-ins are web pages, so this folder has to be served over HTTPS. Choose one of:

- **GitHub Pages** (free, simplest): create a repo named `aptoz-calc`, push this folder's contents to it, and turn on Pages in the repo settings. The URL becomes `https://<account>.github.io/aptoz-calc/`. The code becomes public, but **documents and calculations never leave Word**: everything runs locally in the task pane.
- **Azure Static Web Apps** (free tier, can be private to your tenant), or any internal web server with a valid certificate.
- SharePoint document libraries are **not** suitable, because they download HTML files instead of serving them.

Then open `manifest.xml` and replace `YOUR-HOST` with the host name (for example `aptoz.github.io`). If the folder isn't served at `/aptoz-calc/`, change that path too.

## 2. Install

**Just yourself (testing)**
- *Word on the web:* Home → Add-ins → More Add-ins → My Add-ins → *Upload My Add-in* → choose `manifest.xml`.
- *Word for Windows:* put `manifest.xml` in a shared network folder → File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs → add the share path and tick *Show in Menu* → restart Word → Home → Add-ins → *Shared Folder*.
- *Word for Mac:* copy `manifest.xml` to `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` (create `wef` if it doesn't exist) and restart Word.

**Whole team:** Microsoft 365 admin center → Settings → Integrated apps → *Upload custom apps* → *Office Add-in* → upload `manifest.xml` and assign it to users or groups. The **Calc** button appears on the Home tab (this can take up to 24 h).

## 3. Use

Open the **Calc** button on the Home tab. The panel's *How to write calculations* section has the syntax. In short:

- `name = value unit` defines a variable. Text before `: ` is treated as a label.
- `… = ?` calculates and inserts the result. `… = ? mm` shows the result in mm.
- `a ≤ b ?` checks the condition → ✓ OK / ✗ NOT OK.
- **Auto** recalculates about 1 s after you stop typing. Settings are saved per document.
- Results are content controls holding plain text, so readers without the add-in see the same document. *Unlink all results* freezes them as ordinary text, for example before you issue a document.

## Limitations (v1)

- Calculations are written as **ordinary text lines**, not Word equation objects (Insert → Equation). Fonts and styles work as normal, so you can format the lines as Cambria Math if you prefer that look.
- The whole document is evaluated top to bottom, and a later definition of a name replaces an earlier one.
- A variable named after a unit (`m`, `N`, `s` …) hides that unit. The panel warns when this happens.
- No table summation or currency handling yet.

## Changing it

- New templates: add an entry in `templates.js`.
- New units: add them to `extraUnits` in `engine.js` (math.js syntax, e.g. `ksi: "1000 psi"`).
- To test the engine without Word, run `npm i mathjs` and then `node -e "const m=require('mathjs');const E=require('./engine.js')(m);console.log(E.run([{text:'a = 2 m'},{text:'b = a·3 = ?'}]).results)"`.
