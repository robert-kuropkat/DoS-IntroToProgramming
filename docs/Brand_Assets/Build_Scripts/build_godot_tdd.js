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
  ...brand.titleBlock("Godot (GDScript) - Technical Design Document", "UML Diagrams for the Semester 1 Capstone - Kestrel Watch"),
  p("This document is the Godot-port companion to the Unity Technical Design Document - it shows the same game, drawn as UML, with every box and label matching the Godot Complete Codebase's actual script/field/method names rather than Unity's C# ones. Read the Unity TDD first for the full \"how to read these diagrams\" explanation (class/activity/state diagram conventions) - it isn't repeated here in full."),
  p("Full parity with the Unity TDD's diagram set: one Class Diagram, six Activity diagrams, and four State diagrams - every box and label uses Godot/GDScript's own names throughout (coordinate signs, the static var/class_name pattern, the explicit is_being_destroyed flag, execution-order differences in EnemySpawner, Area2D monitoring/monitorable). A Godot student should never need to open the Unity TDD to understand their own engine's diagrams - this package is self-contained.", { italics: true, color: "555555" }),

  h1("Cross-Reference: GDD -> Diagram -> Code -> Test Plan"),
  xrefTable([
    ["Core Gameplay - title screen", "Activity: Title Screen & Start (below)", "game_manager.gd, player.gd", "Section 1"],
    ["Core Gameplay - waves, scoring variety, bonus enemy, formation marching", "Activity: Spawning a Wave (below)", "enemy_spawner.gd, enemy.gd, formation_controller.gd", "Sections 5, 6, 7"],
    ["Core Gameplay - shooting, shields", "Activity: Shooting & Collision Resolution (below)", "player.gd, bullet.gd, shield.gd, enemy.gd, explosion.gd", "Sections 2, 8"],
    ["Core Gameplay - restart", "Activity: Restart (below)", "game_manager.gd, shield.gd, enemy_spawner.gd, formation_controller.gd", "Section 4"],
    ["World & Characters - salvaged signal-boost tech", "Activity: Power-Up Lifecycle (below)", "power_up_spawner.gd, power_up.gd, player.gd", "Section 9"],
    ["Core Gameplay - waves, score, lives, win/lose", "State: Overall Game (below)", "game_manager.gd", "Section 3"],
    ["World & Characters - Kestrel Watch formation enemies", "State: Formation Movement (below)", "formation_controller.gd, enemy.gd", "Section 7"],
    ["World & Characters - Kestrel's point-defense", "State: A Single Shield (below)", "shield.gd", "Sections 4, 8"],
    ["World & Characters - salvaged signal-boost tech", "State: Player Fire Rate (below)", "player.gd, power_up.gd", "Section 9"],
    ["Core Gameplay, World & Characters - the whole project", "Class Diagram (below)", "all scripts", "every section"],
  ]),

  new Paragraph({ pageBreakBefore: true, children: [] }),
  h1("Class Diagram"),
  p("Every script in the Godot Complete Codebase, in one picture. Note the structural differences called out in its own footer - no Inspector-wired aggregation into EnemySpawner/FormationController the way you might expect from the Unity version's lines (Godot's @export is still a held reference, same as Unity's field - the spawner line IS drawn; only formation_controller is omitted here, same reasoning as Unity's own diagram), and Player.cs + PlayerMovement.cs collapse into one Player class."),
  diagramImage("diagram_godot_class_kestrelwatch", 2326 / 2200, 6.5),
  caption("GDD: Core Gameplay, World & Characters   |   Code: all scripts   |   Test Plan: every section"),

  new Paragraph({ pageBreakBefore: true, children: [] }),
  h1("Activity Diagrams"),
  p("Five diagrams, each tracing one thing the player (or the game) actually does from start to finish, all redrawn natively with Godot's own method and field names."),

  ...diagramSection("Title Screen & Start", "Core Gameplay (title screen stretch feature)", "game_manager.gd, player.gd", "Section 1",
    "diagram_godot_activity_title_start", 760 / 900,
    "What happens between the title screen appearing and Wave 1 actually starting - including the step-count guard (Godot's equivalent of Unity's frame-count guard) that stops the Space press that starts the game from also firing a bullet."),

  ...diagramSection("Spawning a Wave", "Core Gameplay (wave variety, bonus enemy, formation marching)", "enemy_spawner.gd, enemy.gd, formation_controller.gd", "Sections 5, 6, 7",
    "diagram_godot_activity_wave_spawn", 900 / 1020,
    "Every decision EnemySpawner.spawn_enemies() makes for a new wave - including the Godot-specific note that per-enemy speed variance has to be applied by the spawner itself, not enemy.gd's own _ready(), due to Godot's instantiate()-runs-_ready()-immediately execution order."),

  ...diagramSection("Shooting & Collision Resolution", "Core Gameplay (shooting, shields)", "player.gd, bullet.gd, shield.gd, enemy.gd, explosion.gd", "Sections 2, 8",
    "diagram_godot_activity_shoot_collide", 1000 / 1040,
    "From holding Space to a bullet resolving a hit - including the is_being_destroyed flag that stops a Bullet and a Shield from double-counting the same enemy kill (an explicit flag here, not a monitoring/monitorable toggle, since those apply next physics step in Godot, not synchronously)."),

  ...diagramSection("Restart", "Core Gameplay (restart)", "game_manager.gd, shield.gd, enemy_spawner.gd, formation_controller.gd", "Section 4",
    "diagram_godot_activity_restart", 834 / 900,
    "reset_game() restoring everything to a fresh Wave 1 - note that Shields are found and reset through get_tree().get_nodes_in_group() rather than a held array reference, since reset_game() doesn't keep its own list of them."),

  ...diagramSection("Power-Up Lifecycle", "World & Characters (salvaged signal-boost tech)", "power_up_spawner.gd, power_up.gd, player.gd", "Section 9",
    "diagram_godot_activity_powerup", 988 / 900,
    "From PowerUpSpawner's randf_range()-timed spawn, through collection, to the await get_tree().create_timer() call that restores normal fire rate after 5 seconds."),

  new Paragraph({ pageBreakBefore: true, children: [] }),
  h1("State Diagrams"),
  p("Four diagrams - the overall game flow every other diagram feeds into, the formation-marching cycle, and the two smaller state machines (a single Shield, the Player's fire rate) that are easy to overlook but worth seeing drawn out."),

  ...diagramSection("Overall Game", "Core Gameplay (overall game flow)", "game_manager.gd", "Sections 1, 3, 4, 10",
    "diagram_godot_state_game", 560 / 1180,
    "Identical shape to the Unity version's own State: Overall Game diagram - Title, Playing, Won, Lost, Restarting - confirmed here rather than assumed, since this state machine is meant to be engine-independent by design."),

  ...diagramSection("Formation Movement", "World & Characters (Kestrel Watch formation enemies)", "formation_controller.gd, enemy.gd", "Section 7",
    "diagram_godot_state_formation", 420 / 1200,
    "The march-step-reverse cycle every even-numbered wave's regular enemies follow as a group - the bonus enemy runs a second, fully separate copy of this same cycle with its own bonus_direction, never tied to the group's.", 6.0),

  ...diagramSection("A Single Shield", "World & Characters (Kestrel's point-defense)", "shield.gd", "Sections 4, 8",
    "diagram_godot_state_shield", 593 / 1250,
    "visible and monitoring/monitorable are toggled, never queue_free()'d - so there's still a live node for reset_shield() to find and reactivate on restart.", 6.0),

  ...diagramSection("Player Fire Rate", "World & Characters (salvaged signal-boost tech)", "player.gd, power_up.gd", "Section 9",
    "diagram_godot_state_firerate", 342 / 950,
    "fire_cooldown_max dropping from 0.2 to 0.05 for 5 seconds, restored by an awaited timer rather than a Coroutine or Alarm.", 6.0),

  h1("A Note on Scope"),
  p("These diagrams cover the Godot Complete Codebase's first-draft, consolidated state - every Level 3 stretch option built in together, with every lesson learned from Unity's First-Run Test Plan pass already applied (see the Complete Codebase's per-script notes). This is a FIRST DRAFT that hasn't had its own First Run yet - see Godot_Game_Testing_Sidebar.docx for what that means for how to read these diagrams until it has. This document is fully self-contained: every diagram from the Unity TDD's own set has its Godot-native counterpart drawn here, so nothing in this package requires cross-referencing the Unity documentation.", { italics: true, color: "555555" }),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Complete Codebase - Godot Technical Design Document") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("Godot_Technical_Design_Document.docx", buffer);
  console.log("done");
});
