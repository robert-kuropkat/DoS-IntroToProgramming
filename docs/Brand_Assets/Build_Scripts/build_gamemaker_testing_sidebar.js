const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun,
  AlignmentType, LevelFormat, HeadingLevel, ShadingType,
} = require("docx");
const brand = require("./brand.js");

function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] }); }
function h2(text) { return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] }); }
function p(text, opts = {}) { return new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text, ...opts })] }); }
function hook(text) { return new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text, italics: true, color: brand.NAVY2, size: 24 })] }); }
function bullet(text, level = 0) { return new Paragraph({ numbering: { reference: "bullets", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }

const { Table, TableRow, TableCell, BorderStyle, WidthType, VerticalAlign } = require("docx");
const CONTENT_WIDTH = 9360;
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

const numberingConfig = {
  config: [
    { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
  ]
};

const children = [
  ...brand.titleBlock("Game Testing Sidebar - GameMaker Companion", "The Same Four Layers, Applied Before Anyone's Actually Tested This One"),

  hook("The original Game Testing Sidebar was written AFTER the Unity capstone's real First Run - every example in it is something that actually happened. This companion is honest about the difference: the GameMaker port hasn't been played yet, so there's no real First Run story to tell here YET. What follows is what's already true before that happens, and a template for what comes after."),

  h1("Start With the Original Document"),
  p("Game_Testing_Sidebar.docx (the main document, not engine-specific) lays out the four layers every real test pass checks, whether you're thinking about it or not: Is the code correct? Are the tests themselves any good? Is the design actually good? Is OUR process actually good? That framework doesn't change per engine - read it first if you haven't. This companion only covers what's different about applying it to the GameMaker port specifically."),

  h1("What's Already Different About This First Run, Before It Even Happens"),
  p("Like the Godot port, the GameMaker Complete Codebase was written with every Layer-1 finding from Unity's own First Run already folded in from the first draft - see each object's note in GameMaker_Complete_Codebase.docx for the specifics (the cancellable Alarm for the bonus spawn, the explicit broken flag on Shield instead of instance_destroy(), the fully-independent bonus-enemy movement). That means the GameMaker First Run should find FEWER Layer-1 (code-correctness) bugs than Unity's did, by design - not because GML code is inherently more correct, but because this is the third time through the same design, with two rounds of prior lessons already applied.", { italics: true, color: "555555" }),
  calloutBox("What that does NOT mean:", [
    "It does not mean Layer 1 will be empty. GameMaker has its own engine-specific ways to get something subtly wrong that neither Unity nor Godot could - a Collision Event silently never firing because a sprite's Collision Mask is set to \"No Collision\", an Alarm's timing drifting if Room Speed isn't actually 60, a `with (obj_x) { ... other.field ... }` block referencing `other` backwards. Any of these could still produce a real bug the first time someone actually runs the game and watches it closely.",
      "It especially does not excuse skipping Layers 2-4. A test plan that's never been run for real can still be unclear, missing a case, or awkward to execute - that's Layer 2, and it's just as findable on a first read-through as it is mid-playtest.",
      "It does not mean the DESIGN (Layer 3) is automatically right just because the code matches Unity's and Godot's. Wave 2's formation pacing was something a human had to actually feel was wrong once already - porting the already-tuned numbers carries the fix forward, but a human still has to play it and confirm it feels the same way in GameMaker, since framerate, input feel, and Room Speed precision aren't guaranteed identical across three different engines just because the formulas match."]),

  h1("Run the Real First Run, Then Fill This In"),
  p("When you actually play through the GameMaker Manual Play Test Plan for real, treat it exactly like the Unity sidebar's original four sections - and consider turning your own findings into a real, filled-in version of this document afterward, the same way the Unity one exists now. A template for that:", { italics: true, color: "555555" }),
  h2("1. Is the Code Correct?"),
  p("Log anything that fails here the same way the Unity version does - what you expected, what happened, which object/event, which line. If something from the \"already fixed\" list above still breaks in GameMaker specifically, that's valuable: it means something about GameMaker's engine behavior wasn't what the port assumed, not that the original fix was wrong."),
  h2("2. Are the Tests Themselves Any Good?"),
  p("The GameMaker Manual Play Test Plan was written by translating Unity's and Godot's windows/workflow into GameMaker's (the Debug Module's Watch panel instead of pausing in an Inspector or a Remote tab) before anyone actually ran it start to finish. That's exactly the kind of untested assumption Layer 2 exists to catch."),
  h2("3. Is the Design Actually Good?"),
  p("Specifically worth your attention: does Wave 2 still feel like a real escalation in GameMaker, at the same move_speed/max_move_speed/speed_ramp_per_edge numbers tuned by feel in Unity and carried through Godot unchanged? Does bonus_speed_multiplier (1.8) still produce the same \"passes the row by about the midpoint\" feel? This is the third engine running the identical formulas - if it STILL feels right here, that's good evidence the numbers are genuinely engine-independent, not a coincidence of Unity's specific framerate."),
  h2("4. Is OUR Process Actually Good?"),
  p("Worth watching closely on a THIRD engine's First Run specifically: did building GameMaker's version reveal anything about the Unity or Godot Complete Codebase/Setup Guide/Test Plan that was unclear, or an assumption that only one of the first two engines happened to share? That's valuable feedback that flows back into both earlier documents and the course's cross-engine consistency, not just a one-way port."),

  divider(),

  h1("Relationship to Other Documents"),
  bullet("Game_Testing_Sidebar.docx - the full four-layers framework and the Unity First Run's real worked examples; read that one first."),
  bullet("Godot_Game_Testing_Sidebar.docx - the same companion treatment for the Godot port, one engine earlier in this course's rollout."),
  bullet("GameMaker_Manual_Play_Test_Plan.docx / _Fillable.pdf - the actual plan this companion's Section 2 above refers to."),
  bullet("GameMaker_Complete_Codebase.docx - carries every prior lesson forward as a \"lessons learned, applied from the first draft\" note on each object, which is what Section 1 above is pointing at."),
  bullet("Once a real GameMaker First Run happens, consider this document's four numbered sections above the place to replace with what actually happened - the same way Game_Testing_Sidebar.docx itself is a record of Unity's real run, not a hypothetical."),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Game Testing Sidebar - GameMaker Companion") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("GameMaker_Game_Testing_Sidebar.docx", buffer);
  console.log("done");
});
