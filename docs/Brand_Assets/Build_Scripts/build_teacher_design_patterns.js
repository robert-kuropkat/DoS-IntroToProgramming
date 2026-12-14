const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun,
  AlignmentType, LevelFormat, HeadingLevel, ShadingType,
  Table, TableRow, TableCell, BorderStyle, WidthType, VerticalAlign,
} = require("docx");
const brand = require("./brand.js");

function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] }); }
function h2(text) { return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] }); }
function p(text, opts = {}) { return new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text, ...opts })] }); }
function hook(text) { return new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text, italics: true, color: brand.NAVY2, size: 24 })] }); }
function bullet(text, level = 0) { return new Paragraph({ numbering: { reference: "bullets", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }

const CONTENT_WIDTH = 9360;
const border = { style: BorderStyle.SINGLE, size: 2, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };
function headerCell(text, width) {
  return new TableCell({ borders, width: { size: width, type: WidthType.DXA },
    shading: { fill: brand.NAVY2, type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 120, right: 120 },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ children: [new TextRun({ text, bold: true, color: "FFFFFF", size: 18 })] })] });
}
function bodyCell(text, width, opts = {}) {
  return new TableCell({ borders, width: { size: width, type: WidthType.DXA },
    shading: { fill: opts.fill || "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 100, right: 100 },
    verticalAlign: VerticalAlign.TOP,
    children: [new Paragraph({ children: [new TextRun({ text, size: 18 })] })] });
}
function table(headers, widths, rows) {
  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: widths,
    rows: [
      new TableRow({ tableHeader: true, children: headers.map((t, i) => headerCell(t, widths[i])) }),
      ...rows.map((row, ri) => new TableRow({
        children: row.map((t, i) => bodyCell(t, widths[i], { fill: ri % 2 ? "F3F6FA" : "FFFFFF" }))
      }))
    ]
  });
}
function calloutBox(title, lines, opts = {}) {
  const fill = opts.fill || "F3F6FA";
  const edge = opts.edge || brand.NAVY2;
  const children = [new Paragraph({ spacing: { after: 80 }, children: [new TextRun({ text: title, bold: true, color: brand.NAVY })] })];
  lines.forEach((t, i) => children.push(new Paragraph({ spacing: { after: i === lines.length - 1 ? 0 : 60 }, children: [new TextRun({ text: t, size: 20 })] })));
  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [CONTENT_WIDTH],
    rows: [new TableRow({ children: [
      new TableCell({
        borders: {
          top: { style: BorderStyle.SINGLE, size: 2, color: "DDDDDD" },
          bottom: { style: BorderStyle.SINGLE, size: 2, color: "DDDDDD" },
          right: { style: BorderStyle.SINGLE, size: 2, color: "DDDDDD" },
          left: { style: BorderStyle.SINGLE, size: 18, color: edge },
        },
        width: { size: CONTENT_WIDTH, type: WidthType.DXA },
        shading: { fill, type: ShadingType.CLEAR },
        margins: { top: 140, bottom: 140, left: 200, right: 200 },
        verticalAlign: VerticalAlign.TOP,
        children,
      }),
    ] })],
  });
}
function divider() {
  return new Paragraph({ spacing: { before: 100, after: 300 }, border: { bottom: { color: brand.GOLD, space: 4, style: "single", size: 6 } }, children: [] });
}
function engineHeader(text) {
  return new Paragraph({ pageBreakBefore: false, heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] });
}

const numberingConfig = {
  config: [
    { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
  ]
};

const children = [
  ...brand.titleBlock("Teacher's Notes: Cross-Engine Design Patterns", "Kestrel Watch Capstone - Not a Unity-vs-Godot Comparison"),

  hook("This document is for the instructor, not students - it's deliberately kept out of the Godot and Unity student-facing docs so students never need to understand one engine through the lens of another. Instead of comparing Godot to Unity directly, each topic below starts from a hypothetical IDEAL design - what would the perfect, engine-agnostic version of this feature look like, with none of any real engine's limitations? - and then looks at how each real engine actually approximates that ideal, and where it falls short of it. That framing makes the comparison about engine design in general, not about treating either engine as the \"correct\" answer the other one should be measured against."),

  p("Scope note: this currently covers Unity and Godot, the two engines built so far for this capstone. Add a new section per engine (same four-part shape: the ideal, then each engine's own approximation) as GameMaker, Scratch, and any others are built out.", { italics: true, color: "555555" }),

  divider(),

  h1("Topic 1: Shared Game State, Reachable From Anywhere"),
  p("Every engine's version of this project needs one piece of state - score, lives, wave, whether the game is active - that EVERY other script can read and change, without each of those scripts needing to be handed a reference to find it first."),
  calloutBox("The ideal", [
    "A single, built-in concept that is simultaneously: (1) reachable from anywhere by name, with no manual wiring; (2) still able to hold references to specific scene objects (a spawner, a UI label) the way any other object can; and (3) visible and editable in the editor's own inspector/property panel, the same as anything else. No real engine examined so far offers all three without a workaround.",
  ]),
  table(["Engine", "How it approximates the ideal", "Where it falls short"], [1600, 4200, 3560], [
    ["Unity", "public static fields on a GameManager class - reachable from anywhere as GameManager.score, no instance needed.", "A static field can't be wired in the Inspector. The project's own workaround is a static GameManager.instance field, set once in Awake()/Start(), so static methods can reach the one instance's Inspector-assigned references (spawner, sounds) indirectly."],
    ["Godot", "static var on a class_name-tagged script - reachable from anywhere as GameManager.score, no instance needed (requires Godot 4.3+).", "Same limitation, same workaround: a static instance var, set in _ready(), lets static functions reach the one instance's @export-assigned references."],
  ]),
  calloutBox("Why this is worth teaching, not just noting", [
    "Two engines with completely unrelated codebases, built by different companies with different philosophies, independently invented the exact same escape hatch (a static self-reference set once at startup) to solve the exact same gap. That convergence is itself the lesson: when two unrelated systems solve a problem the same way, it's usually because the problem is real and the solution is close to the best available answer with the tools at hand - not a coincidence, and not either engine being poorly designed.",
    "This is also the project's own flagged book/Semester-2 topic (see the Book Notes & ToDo document): Unity's static-GameManager design was questioned specifically because it forces this same workaround, and a non-static redesign was considered as a teaching exercise in its own right. Worth connecting the two discussions when this topic is actually taught.",
  ]),

  divider(),

  h1("Topic 2: A Reusable Template You Stamp Out Copies Of"),
  p("Enemy, Bullet, Explosion, and the power-up all need to exist as a template built once, then spawned as live copies an unknown number of times at runtime - never hand-placed in the scene ahead of time."),
  calloutBox("The ideal", [
    "An asset type that is simultaneously a complete, editable mini-scene (its own nodes, scripts, and properties, editable like anything else in the editor) and a lightweight, instantly-stampable template at runtime, with no meaningful distinction between \"the saved template\" and \"a live instance of it\" other than the instance actually existing in the running game.",
  ]),
  table(["Engine", "What it's called", "How a copy is made at runtime"], [1600, 3200, 4560], [
    ["Unity", "Prefab (a .prefab asset)", "Instantiate(enemyPrefab, position, rotation) - returns the new GameObject"],
    ["Godot", "PackedScene (a .tscn file)", "enemy_scene.instantiate() - returns the new Node, then add_child() actually places it in the tree"],
  ]),
  p("The underlying idea is identical enough that a student fluent in one should recognize the other on sight once told what to look for - this is a good candidate for an explicit \"same idea, different name\" moment when a second engine is introduced, rather than leaving the student to notice the parallel on their own.", { italics: true, color: "555555" }),

  divider(),

  h1("Topic 3: Exposing a Script Variable in the Editor"),
  p("Both engines need a way to let a script variable be set by hand in the editor, per instance, rather than only ever by code."),
  calloutBox("The ideal", [
    "Any variable, in any script, automatically editable in the editor the instant it's declared - no extra keyword, attribute, or decision required, with sensible defaults for how it's displayed (a dropdown for an enum, a color picker for a color, a drag-target for a scene object).",
  ]),
  table(["Engine", "Keyword/attribute", "Default visibility without it"], [1600, 3200, 4560], [
    ["Unity", "[SerializeField] private field; (or a plain public field, visible by default)", "A private field with no attribute is invisible to the Inspector entirely"],
    ["Godot", "@export var field_name: Type", "A plain var with no @export is invisible to the Inspector entirely"],
  ]),
  p("Both engines land on the same answer: visibility is opt-in, not automatic, via a keyword/attribute placed directly on the declaration. Worth noting as a design choice with a real tradeoff - it keeps internal/helper variables out of the Inspector by default, at the cost of needing to remember the keyword for anything that should be visible.", { italics: true, color: "555555" }),

  divider(),

  h1("Topic 4: Guaranteeing a Hit Only Counts Once"),
  p("A Bullet and a Shield can both detect the same Enemy as destroyed in the same frame/physics step - without a guard, that double-counts one kill."),
  calloutBox("The ideal", [
    "A collision/overlap system that guarantees at-most-once delivery per object per physics step automatically, with no possibility of two separate detectors both reporting the same event before either can react to the other.",
  ]),
  table(["Engine", "Guard used", "Why that specific guard"], [1600, 3200, 4560], [
    ["Unity", "Collider.enabled = false, set the instant a hit is detected", "Takes effect synchronously enough in Unity's physics loop that a same-frame double-hit doesn't slip through in practice"],
    ["Godot", "An explicit is_being_destroyed bool flag on Enemy, checked before any hit logic runs", "Area2D.monitoring/monitorable only take effect on the NEXT physics step in Godot, not synchronously - toggling them alone would still allow a same-frame double-hit to slip through, so the flag exists specifically to close that gap"],
  ]),
  p("Neither engine's collision system actually guarantees the ideal on its own - both need an application-level guard, they just differ in which guard is reliable, because of a real, underlying engine-timing difference (when a monitoring toggle actually takes effect). This is a good concrete example that \"the same bug class\" can need a genuinely different fix in a different engine, not just a renamed one.", { italics: true, color: "555555" }),

  divider(),

  h1("Topic 5: Which Direction Is \"Up\"?"),
  p("Every script that moves something vertically has to agree on what increasing Y means."),
  calloutBox("The ideal", [
    "A coordinate convention is, in principle, an arbitrary choice - there's no \"more correct\" answer, only a convention every part of the engine (and every script built on it) has to agree on consistently.",
  ]),
  table(["Engine", "2D convention", "Practical effect"], [1600, 3200, 4560], [
    ["Unity", "+Y is UP (screen-up)", "\"Moving down\" subtracts from Y"],
    ["Godot", "+Y is DOWN (screen-down)", "\"Moving down\" adds to Y - the opposite sign from Unity for the identical on-screen motion"],
  ]),
  p("Worth teaching as a genuine, unavoidable fact of working across engines (or across any two coordinate systems in general, including screen-space vs. world-space within a single engine) rather than something to memorize per-engine - the discipline worth building is \"check the convention before trusting a sign,\" not \"remember that Godot is backwards.\"", { italics: true, color: "555555" }),

  divider(),
  h1("Using This Document"),
  bullet("Each topic above is a self-contained, roughly-one-slide teaching unit - usable individually (e.g., just Topic 4 as part of a lesson on collision) or as a connected set (e.g., a dedicated \"how engines solve the same problem differently\" lecture once a second engine is actually being taught)."),
  bullet("See the Book Notes & ToDo document for specific ToDo entries flagging @export/Inspector exposure, PackedScenes-as-prefabs, and GameManager's static var pattern as possible Semester 2 lecture material - this document is the backing research for those entries, not a replacement for scheduling them."),
  bullet("As GameMaker, Scratch, and other engines get their own Complete Codebase/Setup Guide pairs, add a new row to each table above (and a new topic entirely, if a new pattern shows up that these two engines didn't surface) rather than starting a second comparison document."),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Teacher's Notes - Cross-Engine Design Patterns") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("Teacher_Notes_Cross_Engine_Design_Patterns.docx", buffer);
  console.log("done");
});
