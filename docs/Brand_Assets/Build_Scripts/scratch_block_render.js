// Renders real-looking Scratch block images (PNG buffers) from scratchblocks
// text syntax, for embedding in the visual Complete Codebase document.
//
// Pipeline: scratchblocks (text -> SVG, via a headless jsdom "browser") ->
// resolve scratchblocks' own CSS classes into inline style="" attributes
// (needed because the raw SVG it produces depends on a stylesheet being
// present in the host page - with no page, every block renders solid black)
// -> rasterize the now-self-contained SVG to PNG with cairosvg, which is
// used instead of some pure-JS SVG rasterizer for reliable text/shape
// fidelity matching what a real browser or docx viewer would show.
const { execFileSync } = require("child_process");
const fs = require("fs");
const os = require("os");
const path = require("path");
const cssParser = require("css");

let _sb = null;
let _rules = null;

function buildRules(cssText) {
  const ast = cssParser.parse(cssText);
  const rules = [];
  for (const node of ast.stylesheet.rules) {
    if (node.type !== "rule") continue;
    const decls = {};
    for (const d of node.declarations) {
      if (d.type === "declaration") decls[d.property] = d.value;
    }
    for (let sel of node.selectors || []) {
      sel = sel.trim();
      const classes = (sel.match(/\.[\w-]+/g) || []).map((c) => c.slice(1));
      if (classes.length === 0) continue;
      rules.push({ classes, decls });
    }
  }
  return rules;
}

// "Connector" blocks (this project's flowchart-style continuation/insert
// markers - see build_scratch_complete_codebase.js for how they're used)
// are written into the scratchblocks source as a short plain-text line that
// doesn't match any real block, which scratchblocks renders as its own
// "unrecognized block" fallback (CSS class sb3-obsolete, normally shown
// red) - a real block shape, complete with the matching notch/tab that
// plugs into its neighbors, just not styled like one of the normal
// categories. We restyle those specific elements with a light
// grey-on-white diagonal hatch instead of red, so they read clearly as "not
// a standard block" without breaking the stack's visual flow.
function addHatchPattern(svgRoot) {
  const defs = svgRoot.querySelector("defs");
  if (!defs || defs.querySelector("#connectorHatch")) return;
  const pattern = svgRoot.ownerDocument.createElementNS("http://www.w3.org/2000/svg", "pattern");
  pattern.setAttribute("id", "connectorHatch");
  pattern.setAttribute("width", "8");
  pattern.setAttribute("height", "8");
  pattern.setAttribute("patternTransform", "rotate(45)");
  pattern.setAttribute("patternUnits", "userSpaceOnUse");
  pattern.innerHTML = '<rect width="8" height="8" fill="#ffffff"></rect><line x1="0" y1="0" x2="0" y2="8" stroke="#bbbbbb" stroke-width="3"></line>';
  defs.insertBefore(pattern, defs.firstChild);
}

function styleConnectorBlocks(svgEl) {
  const obsoletePaths = svgEl.querySelectorAll(".sb3-obsolete");
  if (!obsoletePaths.length) return;
  addHatchPattern(svgEl);
  obsoletePaths.forEach((path) => {
    path.setAttribute("style", "fill:url(#connectorHatch);stroke:#999999;stroke-width:1.5");
    const container = path.parentNode;
    if (container) {
      container.querySelectorAll(".sb3-label").forEach((t) => t.setAttribute("style", "fill:#444444;font-weight:bold"));
    }
  });
}

function inlineStyles(root, rules) {
  const all = root.querySelectorAll("[class]");
  all.forEach((el) => {
    const classList = (el.getAttribute("class") || "").split(/\s+/).filter(Boolean);
    const merged = {};
    for (const rule of rules) {
      if (rule.classes.every((c) => classList.includes(c))) {
        Object.assign(merged, rule.decls);
      }
    }
    if (Object.keys(merged).length) {
      const existing = el.getAttribute("style") || "";
      const styleStr = Object.entries(merged).map(([k, v]) => `${k}:${v}`).join(";");
      el.setAttribute("style", existing ? existing + ";" + styleStr : styleStr);
    }
  });
}

function initScratchblocks() {
  if (_sb) return _sb;
  const { JSDOM } = require("jsdom");
  const dom = new JSDOM("<!DOCTYPE html><html><head></head><body></body></html>");
  global.window = dom.window;
  global.document = dom.window.document;
  global.navigator = dom.window.navigator;
  const { createCanvas } = require("@napi-rs/canvas");
  dom.window.HTMLCanvasElement.prototype.getContext = function (type) {
    const c = createCanvas(this.width || 300, this.height || 150);
    return c.getContext(type);
  };
  // scratchblocks is ESM-only; browser.js is the entry point that sets
  // window.scratchblocks as a side effect (see its own source) rather than
  // a normal default export, so we read it back off our injected window.
  return import("scratchblocks/browser.js").then(() => {
    const sb = global.window.scratchblocks;
    sb.appendStyles();
    let css = "";
    document.head.querySelectorAll("style").forEach((s) => (css += s.textContent));
    _rules = buildRules(css);
    _sb = sb;
    return sb;
  });
}

// code: scratchblocks text syntax (one block per line; see
// https://en.scratch-wiki.info/wiki/Block_Plugin/Syntax). Returns a Buffer
// containing a PNG image of the rendered block stack.
async function renderBlocksToPng(code, { scale = 1.6 } = {}) {
  const sb = await initScratchblocks();
  const doc = sb.parse(code, { style: "scratch3", languages: ["en"] });
  const view = sb.newView(doc, { style: "scratch3", scale });
  const svgEl = view.render();
  inlineStyles(svgEl, _rules);
  styleConnectorBlocks(svgEl);
  let svgStr = svgEl.outerHTML;
  // cairosvg doesn't parse the CSS "font" shorthand (weight+size+family in
  // one declaration), silently falling back to a default font with
  // different glyph metrics than scratchblocks laid the text out for -
  // every letter overlaps its neighbor because the text POSITIONS assume
  // Helvetica/Arial-like widths but the SUBSTITUTE font renders narrower.
  // Expand to explicit longhand properties, pointed at an installed
  // Arial-metric-compatible family, so position and rendered width agree.
  svgStr = svgStr.replace(
    /font:\s*(\d+)\s+([\d.]+pt)\s+[^;"]+/g,
    "font-weight:$1;font-size:$2;font-family:Liberation Sans,Arial,sans-serif"
  );

  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "sbrender-"));
  const svgPath = path.join(tmpDir, "block.svg");
  const pngPath = path.join(tmpDir, "block.png");
  fs.writeFileSync(svgPath, svgStr);
  execFileSync("python3", [
    "-c",
    "import cairosvg,sys; cairosvg.svg2png(url=sys.argv[1], write_to=sys.argv[2], scale=2)",
    svgPath,
    pngPath,
  ]);
  const png = fs.readFileSync(pngPath);
  const dims = readPngDims(png);
  fs.rmSync(tmpDir, { recursive: true, force: true });
  return { buffer: png, width: dims.width, height: dims.height };
}

function readPngDims(buf) {
  // PNG IHDR chunk: width/height are the 4-byte big-endian ints at offset 16/20
  return { width: buf.readUInt32BE(16), height: buf.readUInt32BE(20) };
}

module.exports = { renderBlocksToPng };
