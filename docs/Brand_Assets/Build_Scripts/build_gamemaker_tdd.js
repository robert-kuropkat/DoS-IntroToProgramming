const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, ShadingType, Table, TableRow, TableCell, BorderStyle, WidthType, VerticalAlign, ImageRun, LevelFormat } = require("docx");
const brand = require("./brand.js");

const CONTENT_WIDTH = 9360;

function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] }); }
function h2(text) { return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] }); }
function p(text, opts = {}) { return new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text, ...opts })] }); }
function bullet(text, level = 0) { return new Paragraph({ numbering: { reference: "bullets", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }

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
  ...brand.titleBlock("GameMaker (GML) - Technical Design Document", "UML Diagrams for the Semester 1 Capstone - Kestrel Watch"),
  p("This document is the GameMaker-port companion to the Unity Technical Design Document - it shows the same game, drawn as UML, with every box and label matching the GameMaker Complete Codebase's actual object/variable/event names rather than Unity's C# ones. Read the Unity TDD first for the full \"how to read these diagrams\" explanation - it isn't repeated here in full."),
  p("Full parity with the Unity TDD's diagram set: one Class Diagram, six Activity diagrams, and four State diagrams - every box and label uses GameMaker's own object/variable/event names throughout (no Inspector-wired references at all, Collision Events instead of trigger callbacks, Alarms instead of Coroutines/Timers, the explicit being_destroyed flag). A GameMaker student should never need to open the Unity TDD to understand their own engine's diagrams - this package is self-contained.", { italics: true, color: "555555" }),
  p("Class Diagram note: GameMaker objects don't hold typed reference fields to each other the way Unity components and Godot nodes do (no Inspector-style drag-and-drop wiring) - they reach each other with `with (obj_x) { ... }` instead. That means this document's Class Diagram looks different in a genuinely structural way, not just relabeled boxes - see its own footer for what that changes.", { italics: true, color: "555555" }),

  h1("Cross-Reference: GDD -> Diagram -> Code -> Test Plan"),
  xrefTable([
    ["Core Gameplay - title screen", "Activity: Title Screen & Start (below)", "obj_game_manager, obj_player", "Section 1"],
    ["Core Gameplay - waves, scoring variety, bonus enemy, formation marching", "Activity: Spawning a Wave (below)", "obj_enemy_spawner, obj_enemy, obj_formation_controller", "Sections 5, 6, 7"],
    ["Core Gameplay - shooting, shields", "Activity: Shooting & Collision Resolution (below)", "obj_player, obj_bullet, obj_shield, obj_enemy, obj_explosion", "Sections 2, 8"],
    ["Core Gameplay - restart", "Activity: Restart (below)", "scr_reset_game, obj_shield, obj_enemy_spawner, obj_formation_controller", "Section 4"],
    ["World & Characters - salvaged signal-boost tech", "Activity: Power-Up Lifecycle (below)", "obj_power_up_spawner, obj_power_up, obj_player", "Section 9"],
    ["Core Gameplay - waves, score, lives, win/lose", "State: Overall Game (below)", "obj_game_manager, scr_register_kill/scr_register_escape/scr_wave_cleared", "Section 3"],
    ["World & Characters - Kestrel Watch formation enemies", "State: Formation Movement (below)", "obj_formation_controller, obj_enemy", "Section 7"],
    ["World & Characters - Kestrel's point-defense", "State: A Single Shield (below)", "obj_shield", "Sections 4, 8"],
    ["World & Characters - salvaged signal-boost tech", "State: Player Fire Rate (below)", "obj_player, obj_power_up", "Section 9"],
    ["Core Gameplay, World & Characters - the whole project", "Class Diagram (below)", "all objects + scripts", "every section"],
  ]),

  new Paragraph({ pageBreakBefore: true, children: [] }),
  h1("Class Diagram"),
  p("Every object in the GameMaker Complete Codebase, in one picture - shown by instance variables and Events rather than strict fields/methods, since that's how GameMaker itself organizes an object. Read the footer closely: there are deliberately NO aggregation lines between obj_game_manager, obj_enemy_spawner, and obj_formation_controller here, unlike the Unity/Godot versions - GameMaker reaches those objects via `with()`, not a held reference, so there's no field for a line to represent."),
  diagramImage("diagram_gamemaker_class_kestrelwatch", 1932 / 2200, 6.5),
  caption("GDD: Core Gameplay, World & Characters   |   Code: all objects + scripts   |   Test Plan: every section"),

  new Paragraph({ pageBreakBefore: true, children: [] }),
  h1("Activity Diagrams"),
  p("Five diagrams, each tracing one thing the player (or the game) actually does from start to finish, all redrawn natively with GameMaker's own object/script/event names."),

  ...diagramSection("Title Screen & Start", "Core Gameplay (title screen stretch feature)", "obj_game_manager, obj_player", "Section 1",
    "diagram_gamemaker_activity_title_start", 844 / 1000,
    "What happens between the title screen appearing and Wave 1 actually starting - including the global.step_count guard (maintained in obj_game_manager's Begin Step Event, which runs before every object's own Step Event the same tick) that stops the Space press that starts the game from also firing a bullet."),

  ...diagramSection("Spawning a Wave", "Core Gameplay (wave variety, bonus enemy, formation marching)", "obj_enemy_spawner, obj_enemy, obj_formation_controller", "Sections 5, 6, 7",
    "diagram_gamemaker_activity_wave_spawn", 971 / 1100,
    "Every decision scr_spawn_enemies() makes for a new wave - including the GameMaker-specific note that per-enemy speed variance has to be applied by the spawner itself, not obj_enemy's own Create Event, since instance_create_layer() runs Create BEFORE the spawner can set speed_y on the new instance."),

  ...diagramSection("Shooting & Collision Resolution", "Core Gameplay (shooting, shields)", "obj_player, obj_bullet, obj_shield, obj_enemy, obj_explosion", "Sections 2, 8",
    "diagram_gamemaker_activity_shoot_collide", 1058 / 1100,
    "From holding Space to a bullet resolving a hit via GameMaker's native Collision Event - including the being_destroyed flag that stops a Bullet and a Shield from double-counting the same enemy kill (needed because a Collision Event still fires on an invisible instance in GameMaker, unlike Godot's monitoring/monitorable toggle)."),

  ...diagramSection("Restart", "Core Gameplay (restart)", "scr_reset_game, obj_shield, obj_enemy_spawner, obj_formation_controller", "Section 4",
    "diagram_gamemaker_activity_restart", 834 / 900,
    "scr_reset_game() restoring everything to a fresh Wave 1 - note that every Shield is reset via with (obj_shield) scr_reset_shield(), GameMaker's reach-every-instance-of-this-object construct, rather than a held array reference."),

  ...diagramSection("Power-Up Lifecycle", "World & Characters (salvaged signal-boost tech)", "obj_power_up_spawner, obj_power_up, obj_player", "Section 9",
    "diagram_gamemaker_activity_powerup", 988 / 900,
    "From obj_power_up_spawner's random_range()-timed spawn via instance_create_layer(), through collection, to the Alarm 0 Event that restores normal fire rate after 5 seconds."),

  new Paragraph({ pageBreakBefore: true, children: [] }),
  h1("State Diagrams"),
  p("Four diagrams - the overall game flow every other diagram feeds into, the formation-marching cycle, and the two smaller state machines (a single Shield, the Player's fire rate) that are easy to overlook but worth seeing drawn out."),

  ...diagramSection("Overall Game", "Core Gameplay (overall game flow)", "obj_game_manager, global.* state", "Sections 1, 3, 4, 10",
    "diagram_gamemaker_state_game", 593 / 1250,
    "Identical shape to the Unity and Godot versions' own State: Overall Game diagrams - Title, Playing, Won, Lost, Restarting - confirmed here rather than assumed, since this state machine is meant to be engine-independent by design."),

  ...diagramSection("Formation Movement", "World & Characters (Kestrel Watch formation enemies)", "obj_formation_controller, obj_enemy", "Section 7",
    "diagram_gamemaker_state_formation", 441 / 1260,
    "The march-step-reverse cycle every even-numbered wave's regular enemies follow as a group - the bonus enemy runs a second, fully separate copy of this same cycle with its own bonus_direction, never tied to the group's.", 6.0),

  ...diagramSection("A Single Shield", "World & Characters (Kestrel's point-defense)", "obj_shield", "Sections 4, 8",
    "diagram_gamemaker_state_shield", 593 / 1250,
    "visible is toggled, never instance_destroy()'d - so there's still a live instance for scr_reset_game() to find (via with (obj_shield)) and reactivate on restart.", 6.0),

  ...diagramSection("Player Fire Rate", "World & Characters (salvaged signal-boost tech)", "obj_player, obj_power_up", "Section 9",
    "diagram_gamemaker_state_firerate", 342 / 950,
    "fire_cooldown_max dropping from 0.2 to 0.05 for 5 seconds, restored by alarm[0] rather than a Coroutine or an awaited timer.", 6.0),

  h1("A Note on Scope"),
  p("These diagrams cover the GameMaker Complete Codebase's first-draft, consolidated state - every Level 3 stretch option built in together, with every lesson learned from both the Unity First-Run Test Plan pass AND the Godot port already applied (see the Complete Codebase's per-object notes). This is a FIRST DRAFT that hasn't had its own First Run yet - see GameMaker_Game_Testing_Sidebar.docx for what that means for how to read these diagrams until it has. This document is fully self-contained: every diagram from the Unity TDD's own set has its GameMaker-native counterpart drawn here, so nothing in this package requires cross-referencing the Unity documentation.", { italics: true, color: "555555" }),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Complete Codebase - GameMaker Technical Design Document") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("GameMaker_Technical_Design_Document.docx", buffer);
  console.log("done");
});
