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
function bullet(text, level = 0) { return new Paragraph({ numbering: { reference: "bullets", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }
// One Paragraph PER LINE (not soft line breaks inside one paragraph) - a soft
// break (<w:br/>) has no reliable newline in the underlying PDF text layer,
// so copy-pasting a soft-broken block out of the PDF collapses it to one
// long line. A real paragraph boundary is what both Word and PDF readers
// treat as an actual line break on copy, so every code line gets its own
// Paragraph, with zero spacing between them so they still read as one block.
//
// codeLine() fixes three further copy-paste failures found after the
// paragraph-per-line fix above (confirmed with pdftotext and a raw PDF
// character dump - see Rule 17):
//  1. A literal tab character renders as a visual gap (LibreOffice's own tab-
//     stop handling) but produces ZERO actual character data in the PDF - it
//     is a pure cursor-position jump, not a drawn glyph - so it disappears
//     completely on copy even though four literal space characters in the
//     same spot DO survive. Tabs are expanded to 4 spaces before anything
//     else runs.
//  2. A long run of internal spaces used to visually align things like
//     "hasLost          = true;" is real character data, but it's exactly
//     the kind of gap many real PDF readers' copy/select logic misreads as
//     a line break (splitting one line into two) or silently collapses.
//     Only the LEADING indentation run is left alone; any run of 2+ spaces
//     after that is collapsed to a single space (normal code style anyway).
//  3. A truly empty line has no drawn character at all, so there is nothing
//     for any extraction method - or a real copy/paste - to anchor a line
//     break to, and the blank line silently vanishes, running two blocks of
//     code together. A blank line is given one literal space of real (if
//     invisible, against the shaded background) text content instead.
function codeLine(raw) {
  let s = raw.replace(/\t/g, "    ");
  const m = s.match(/^( *)([\s\S]*)$/);
  const indent = m[1];
  const rest = m[2].replace(/ {2,}/g, " ");
  const result = indent + rest;
  return result.length === 0 ? " " : result;
}
function code(lines) {
  return lines.map((raw, i) => new Paragraph({
    spacing: { before: i === 0 ? 80 : 0, after: i === lines.length - 1 ? 240 : 0 },
    indent: { left: 180 },
    shading: { fill: "F0F0F0", type: ShadingType.CLEAR },
    children: [new TextRun({ text: codeLine(raw), font: "Consolas", size: 18 })],
  }));
}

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
  ...brand.titleBlock("Godot Sidebars", "Three Things This Capstone Uses That Lessons 1-15 Didn't Teach Yet"),

  p("The Godot Complete Codebase and Setup Guide use three Godot features the course's regular lessons haven't formally introduced yet: @export (putting a variable in the Inspector), PackedScenes (Godot's reusable, stamp-out-copies-at-runtime asset), and static var (shared state reachable without an instance reference). All three are genuinely good, idiomatic Godot - not shortcuts or advanced-only tricks - so this document explains each one in plain terms before you run into it in the code.", { italics: true, color: "555555" }),

  h1("@export: Putting a Variable in the Inspector"),
  p("Every node you click on in Godot's editor shows a panel of properties on the right - the Inspector. A Sprite2D's Texture, a Timer's Wait Time, an Area2D's Monitoring checkbox: all of those are properties Godot itself already knows about and shows automatically."),
  p("@export does the same thing for a variable YOU write in a script. Put @export in front of a variable declaration, and that variable shows up in the Inspector too, for that specific node - editable by clicking, typing, or dragging something onto it, with no code changes needed."),
  ...code([
    "extends Node",
    "",
    "@export var spawner: EnemySpawner   # shows up as a field you can drag the",
    "                                     # EnemySpawner node onto, in the Inspector",
    "@export var move_speed: float = 4.5 # shows up as a number field, starting at 4.5",
  ]),
  calloutBox("Why this matters", [
    "Tuning without touching code. move_speed, step_down, fall_speed, and similar values throughout this project are all @export fields specifically so they can be adjusted by feel - playtest, nudge the number in the Inspector, playtest again - without editing a single line of script.",
    "Wiring one script to another. A script can't just \"know about\" another specific node by name - @export is how you hand it one: drag the EnemySpawner node onto GameManager's spawner field, and now game_manager.gd can call spawner.spawn_enemies() directly.",
    "An empty @export is still a real bug. If a field like spawner is left unassigned (showing \"None\" / empty in the Inspector), the game compiles and runs fine right up until the first line of code that tries to use it - then it fails with a null-reference error. Always double-check every @export field actually has something assigned before assuming a bug is in the code itself.",
  ]),

  divider(),

  h1("PackedScenes: Godot's Prefabs"),
  p("Enemy, Bullet, Explosion, and PowerUp in this project are never placed directly in the Main scene. Instead, each one is built once, on its own, saved as its own .tscn file - a PackedScene - and the running game creates copies of it on demand with a single line of code."),
  ...code([
    "@export var enemy_scene: PackedScene   # dragged in: Enemy.tscn, from the editor",
    "",
    "var new_enemy: Enemy = enemy_scene.instantiate()  # a brand-new, live copy",
    "get_tree().current_scene.add_child(new_enemy)     # actually puts it in the game",
  ]),
  calloutBox("Why build it this way instead of placing nodes directly", [
    "You don't know how many you'll need. A wave might need 5 enemies, or 9 - you can't place a fixed number of Enemy nodes in the editor ahead of time and have that work for every wave.",
    "One edit, every copy updates. Change Enemy.tscn's sprite, collision shape, or script once, and every future instantiate() call picks up that change - you're never re-editing five separately-placed copies of the same thing.",
    "This is the exact same idea other engines call by other names - a template asset you stamp out live copies of at runtime, rather than something you hand-place once. Worth recognizing the pattern if you've used (or go on to use) a different engine: the name changes, the idea doesn't.",
  ]),

  divider(),

  h1("static var: Shared State Without an Instance"),
  p("Normally, a script's variables belong to ONE specific node - Enemy A's health and Enemy B's health are two completely separate values, even though they're both run by the same enemy.gd script. That's the normal, expected behavior for almost everything in this project."),
  p("GameManager is the one deliberate exception. score, lives, wave, game_active, and the rest all need to be the SAME single value no matter which script asks for them - Enemy needs to report a kill to the same score Bullet does, Player needs to check the same game_active flag HUD displays. static var is what makes that possible: a static variable belongs to the SCRIPT ITSELF (more precisely, the class), not to any one instance of it."),
  ...code([
    "extends Node",
    "class_name GameManager",
    "",
    "static var score: int = 0",
    "static var lives: int = 3",
    "",
    "static func register_kill(points: int = 10) -> void:",
    "\tscore += points",
  ]),
  calloutBox("What this buys you", [
    "Reachable from anywhere, with class_name. Because GameManager also declares class_name GameManager, any other script can read or change this shared state as GameManager.score, GameManager.lives, and so on - no need to first find or hold a reference to \"the\" GameManager node.",
    "One value, not many. Without static, every script that wanted its own copy of score would need the GameManager NODE handed to it directly (the same @export-wiring idea above) - workable, but static var is what lets this particular shared-state case skip that step entirely.",
    "Requires Godot 4.3 or later. static var on a script-level class is a relatively recent Godot feature - this is why the Complete Codebase and Setup Guide both call that version out as a requirement.",
  ]),

  divider(),
  p("None of these three are \"advanced\" Godot - they're ordinary tools for ordinary problems (tuning values, stamping out copies, sharing state). They just hadn't come up naturally in the course's lessons yet before this capstone needed all three at once.", { italics: true, color: "555555" }),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Godot Sidebars") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("Godot_Sidebars.docx", buffer);
  console.log("done");
});
