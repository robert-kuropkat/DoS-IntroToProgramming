const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, ShadingType, Table, TableRow, TableCell, BorderStyle, WidthType, VerticalAlign, ImageRun, LevelFormat } = require("docx");
const brand = require("./brand.js");

const CONTENT_WIDTH = 9360;

function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] }); }
function h2(text) { return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] }); }
function p(text, opts = {}) { return new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text, ...opts })] }); }
function bullet(text, level = 0) { return new Paragraph({ numbering: { reference: "bullets", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }

// First-Run Test Plan fix: the TDD now uses the black-and-white diagram
// variant (gen_unity_tdd_diagrams.py --bw, "_bw.png") - this is part of the
// same printed testing/capstone packet as the Test Plan and Complete
// Codebase, and all three get reprinted a lot more than they're viewed on
// screen. Slide decks and other lesson materials are untouched and keep the
// navy/gold diagrams.
function diagramImage(name, aspect, widthIn = 6.5) {
  const data = fs.readFileSync(name + "_bw.png");
  const w = widthIn, h = widthIn * aspect;
  return new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 80 },
    children: [new ImageRun({ data, transformation: { width: Math.round(w * 96), height: Math.round(h * 96) }, type: "png" })] });
}
function caption(text) {
  return new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 240 },
    children: [new TextRun({ text, italics: true, color: "777777", size: 18 })] });
}
function diagramSection(title, gdd, code, testPlan, name, aspect, blurb, widthIn = 6.5) {
  return [
    h2(title),
    p(blurb),
    diagramImage(name, aspect, widthIn),
    caption(`GDD: ${gdd}   |   Code: ${code}   |   Test Plan: ${testPlan}`),
  ];
}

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
    shading: { fill: opts.fill || "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 60, bottom: 60, left: 100, right: 100 },
    verticalAlign: VerticalAlign.TOP,
    children: [new Paragraph({ children: [new TextRun({ text, size: 17 })] })] });
}
function xrefTable(rows) {
  const headers = ["GDD Section", "Diagram", "Code (Complete Codebase)", "Test Plan"];
  const widths = [1800, 2800, 3160, 1600];
  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: widths,
    rows: [
      new TableRow({ tableHeader: true, cantSplit: true, children: headers.map((t, i) => headerCell(t, widths[i])) }),
      ...rows.map((row, ri) => new TableRow({
        cantSplit: true,
        children: row.map((t, i) => bodyCell(t, widths[i], { fill: ri % 2 ? "F3F6FA" : "FFFFFF" }))
      }))
    ]
  });
}

const numberingConfig = { config: [
  { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
]};

const children = [
  ...brand.titleBlock("Unity (C#) - Technical Design Document", "UML Diagrams for the Semester 1 Capstone - Kestrel Watch"),
  p("This document is the visual bridge between the Game Design Document and the Complete Codebase: it shows the same game described in the GDD, drawn as UML, so a student can look at a design idea, find the diagram that represents it, and trace straight from there into the actual C# scripts. It is not a restatement of either document - the GDD says what the game is and why; the Complete Codebase has the real, complete code; this document shows the shape and flow connecting the two."),
  p("Three kinds of diagram are used, each answering a different question: the Class Diagram (one, covering the whole project) answers \"what pieces exist, and what do they know about each other?\" The Activity Diagrams answer \"what actually happens, step by step, when the player does something?\" The State Diagrams answer \"what states can a thing be in, and what makes it change?\" Every Activity and State diagram also lines up with a numbered section of the Manual Play Test Plan - these aren't three separate deliverables, they're three views of one project, and testing a feature is how you confirm its diagram is actually true."),

  h1("How to Read These Diagrams"),
  bullet("Class Diagram: each box is one script. The top compartment is its name, the middle lists a few of its key fields (not all of them - see the Complete Codebase for every field), and the bottom lists a few of its key methods. A solid arrow means \"calls a method on, or reads a value from.\" A dashed arrow means \"creates (Instantiate).\""),
  bullet("Activity Diagrams: a filled circle is the start. A diamond is a decision - the two paths out of it are always labeled Yes/No (or the specific condition). A rounded box is a step that happens. A circle with a ring around it is the end."),
  bullet("State Diagrams: each rounded box is a state something can be in at a given moment (not a step that happens once - a condition that holds for a while). Arrows between states are labeled with what causes that change."),
  bullet("Every diagram's own caption line names the GDD section it represents, the code file(s) it maps to, and the Manual Play Test Plan section that exercises it - the same three columns as the cross-reference table below, repeated on each diagram so you never have to flip back to look it up."),

  h1("Cross-Reference: GDD -> Diagram -> Code -> Test Plan"),
  p("Start wherever you already are. Reading the GDD and want to see the structure behind an idea? Find its row here. Looking at a diagram and want the GDD's reasoning or the exact code? Same row, read left or right. About to test something and want to know what it's supposed to do first? Same row again.", { italics: true, color: "555555" }),
  xrefTable([
    ["Core Gameplay - title screen", "Activity: Title Screen & Start", "GameManager.cs, Player.cs", "Section 1"],
    ["Core Gameplay - waves, scoring variety, bonus enemy, formation marching", "Activity: Spawning a Wave", "EnemySpawner.cs, Enemy.cs, FormationController.cs", "Sections 5, 6, 7"],
    ["Core Gameplay - shooting, shields", "Activity: Shooting & Collision Resolution", "Player.cs, Bullet.cs, Shield.cs, Enemy.cs, Explosion.cs", "Sections 2, 8"],
    ["Core Gameplay - waves, score, lives, win/lose", "Activity: An Enemy Leaves the Screen", "GameManager.cs", "Section 3"],
    ["World & Characters - salvaged signal-boost tech", "Activity: Power-Up Lifecycle", "PowerUpSpawner.cs, PowerUp.cs, Player.cs", "Section 9"],
    ["Core Gameplay - restart", "Activity: Restart", "GameManager.cs, Shield.cs, EnemySpawner.cs", "Section 4"],
    ["Core Gameplay - overall game flow", "State: Overall Game", "GameManager.cs", "Sections 1, 3, 4, 10"],
    ["World & Characters - Kestrel's point-defense", "State: A Single Shield", "Shield.cs", "Sections 4, 8"],
    ["World & Characters - salvaged signal-boost tech", "State: Player Fire Rate", "Player.cs, PowerUp.cs", "Section 9"],
    ["World & Characters - Kestrel Watch formation enemies", "State: Formation Movement", "FormationController.cs, Enemy.cs", "Section 7"],
    ["Core Gameplay, World & Characters - the whole project", "Class Diagram", "all 12 scripts", "every section"],
  ]),

  new Paragraph({ pageBreakBefore: true, children: [] }),
  h1("Class Diagram"),
  p("Every script in the Complete Codebase, in one picture. This is the map to keep coming back to - every Activity and State diagram that follows is a close-up of one piece of this picture in motion."),
  diagramImage("diagram_class_kestrelwatch", 2096 / 2200, 6.5),
  caption("GDD: Core Gameplay, World & Characters   |   Code: all 12 scripts   |   Test Plan: every section"),

  new Paragraph({ pageBreakBefore: true, children: [] }),
  h1("Activity Diagrams"),
  p("Six diagrams, each tracing one thing the player (or the game) actually does from start to finish. Together they cover every numbered section of the Manual Play Test Plan."),

  ...diagramSection("Title Screen & Start", "Core Gameplay (title screen stretch feature)", "GameManager.cs, Player.cs", "Section 1",
    "diagram_activity_title_start", 760 / 900,
    "What happens between the title screen appearing and Wave 1 actually starting - including the frame-count guard that stops the Space press that starts the game from also firing a bullet."),

  ...diagramSection("Spawning a Wave", "Core Gameplay (wave variety, bonus enemy, formation marching)", "EnemySpawner.cs, Enemy.cs, FormationController.cs", "Sections 5, 6, 7",
    "diagram_activity_wave_spawn", 900 / 1020,
    "Every decision EnemySpawner.SpawnEnemies() makes for a new wave: lane mode vs. formation mode, the striping/scoring/speed-variety polish, and the bonus enemy check."),

  ...diagramSection("Shooting & Collision Resolution", "Core Gameplay (shooting, shields)", "Player.cs, Bullet.cs, Shield.cs, Enemy.cs, Explosion.cs", "Sections 2, 8",
    "diagram_activity_shoot_collide", 1000 / 1040,
    "From holding Space to a bullet resolving a hit - including the other.enabled guard that stops a Bullet and a Shield from double-counting the same enemy kill."),

  ...diagramSection("An Enemy Leaves the Screen", "Core Gameplay (waves, score, lives, win/lose)", "GameManager.cs", "Section 3",
    "diagram_activity_wave_progress", 900 / 1000,
    "What GameManager checks every time an enemy is gone - by kill, escape, or Shield - on the way to deciding whether the wave, and then the game, is over."),

  ...diagramSection("Power-Up Lifecycle", "World & Characters (salvaged signal-boost tech)", "PowerUpSpawner.cs, PowerUp.cs, Player.cs", "Section 9",
    "diagram_activity_powerup", 900 / 820,
    "From PowerUpSpawner's timed drop through collection to the five-second rapid-fire window and its own automatic expiry.", 5.6),

  ...diagramSection("Restart", "Core Gameplay (restart)", "GameManager.cs, Shield.cs, EnemySpawner.cs", "Section 4",
    "diagram_activity_restart", 760 / 820,
    "What ResetGame() actually touches - including the Shield reset, easy to miss since Shields are hand-placed, not spawned.", 5.6),

  new Paragraph({ pageBreakBefore: true, children: [] }),
  h1("State Diagrams"),
  p("Four diagrams, each covering something in the game that sits in one of a small number of states for a while, rather than happening once and finishing. Where an Activity diagram shows the steps of an event, a State diagram shows what's true in between events."),

  ...diagramSection("Overall Game", "Core Gameplay (overall game flow)", "GameManager.cs", "Sections 1, 3, 4, 10",
    "diagram_state_game", 560 / 1180,
    "The state every other diagram in this document ultimately feeds into or out of - Title, Playing, Won, Lost, Restarting."),

  ...diagramSection("A Single Shield", "World & Characters (Kestrel's point-defense)", "Shield.cs", "Sections 4, 8",
    "diagram_state_shield", 500 / 1180,
    "hitsRemaining counts down through Intact and Damaged to Destroyed - and how ResetGame() brings every Shield back to Intact on restart."),

  ...diagramSection("Player Fire Rate", "World & Characters (salvaged signal-boost tech)", "Player.cs, PowerUp.cs", "Section 9",
    "diagram_state_firerate", 360 / 1000,
    "Only two states - but worth its own diagram since a power-up pickup and a five-second timer are the only two things allowed to move the Player between them.", 5.8),

  ...diagramSection("Formation Movement", "World & Characters (Kestrel Watch formation enemies)", "FormationController.cs, Enemy.cs", "Section 7",
    "diagram_state_formation", 420 / 1040,
    "The march-step-reverse cycle every even-numbered wave's enemies follow as a group, independent of each enemy's own (unused, while marching) speed field.", 6.0),

  h1("A Note on Scope"),
  p("These diagrams cover the Complete Codebase's final, consolidated state - every Level 3 stretch option from Lessons 4-10 plus all five of Lesson 14's stretch features, built in together rather than a student's own in-class pick of one or two. If your own project only implements some of these, that's expected and correct for a live Lesson 14 submission - use the diagrams for the pieces you actually built, and treat the rest as a preview of where the design can go.", { italics: true, color: "555555" }),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Complete Codebase - Unity Technical Design Document") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("Unity_Technical_Design_Document.docx", buffer);
  console.log("done");
});
