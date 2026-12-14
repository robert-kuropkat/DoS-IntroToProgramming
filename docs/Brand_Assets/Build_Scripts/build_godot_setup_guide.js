const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, ShadingType, Table, TableRow, TableCell, BorderStyle, WidthType, VerticalAlign } = require("docx");
const brand = require("./brand.js");

function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] }); }
function h2(text) { return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] }); }
function h3(text) { return new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(text)] }); }
function p(text, opts = {}) { return new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text, ...opts })] }); }
function bullet(text, level = 0) { return new Paragraph({ numbering: { reference: "bullets", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }
function mono(text) { return new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text, font: "Consolas", size: 20 })] }); }
// Tree-hierarchy line: depth is communicated through paragraph indent (not
// literal leading spaces), so a long description that word-wraps stays
// indented to the node's own depth on every wrapped line - it can never
// wrap back out to the left margin and read as a new, shallower node.
const INDENT_PER_LEVEL = 260;
function treeLine(depth, nodeText, desc) {
  const children = [new TextRun({ text: nodeText, font: "Consolas", size: 20, bold: true })];
  if (desc) children.push(new TextRun({ text: "  " + desc, font: "Consolas", size: 19, color: "555555" }));
  return new Paragraph({ spacing: { after: 40 }, indent: { left: depth * INDENT_PER_LEVEL }, children });
}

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
    shading: { fill: opts.fill || "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 60, bottom: 60, left: 100, right: 100 },
    verticalAlign: VerticalAlign.TOP,
    children: [new Paragraph({ children: [new TextRun({ text, size: 18, font: opts.mono ? "Consolas" : "Arial" })] })] });
}
function table(headers, widths, rows, monoCols = []) {
  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: widths,
    rows: [
      new TableRow({ tableHeader: true, children: headers.map((t, i) => headerCell(t, widths[i])) }),
      ...rows.map((row, ri) => new TableRow({
        children: row.map((t, i) => bodyCell(t, widths[i], { fill: ri % 2 ? "F3F6FA" : "FFFFFF", mono: monoCols.includes(i) }))
      }))
    ]
  });
}

const { LevelFormat, AlignmentType: AT } = require("docx");
const numberingConfig = {
  config: [
    { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AT.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
  ]
};

const children = [
  ...brand.titleBlock("Godot (GDScript) - Editor Setup Guide", "Companion to the Complete Codebase - Semester 1 Capstone"),
  p("The code alone won't run - several values only exist as Inspector-exported fields, and the scene tree, PackedScenes, and Input Map actions all need to be built by hand first. This document covers that setup, by node, in scene-tree order. Requires Godot 4.3 or later - the Complete Codebase's game_manager.gd and formation_controller.gd use `static var`, which needs that version."),
  p("New to @export, PackedScenes, or static var? Godot_Sidebars.docx covers all three in plain terms before you need them below.", { italics: true, color: "555555" }),

  h1("Scene Tree - Main Scene"),
  p("The full tree, as the reference project builds it. Indentation shows parent/child.", { italics: true, color: "555555" }),
  treeLine(0, "Main (Node2D)", "the root of the main scene"),
  treeLine(1, "Camera2D"),
  treeLine(1, "GameManager", "<- game_manager.gd"),
  treeLine(2, "SfxPlayer (AudioStreamPlayer)", "assigned to GameManager's sfx_player export - a plain dragged reference, not looked up by name, so any name/location works as long as it's assigned"),
  treeLine(1, "EnemySpawner", "<- enemy_spawner.gd"),
  treeLine(2, "BonusTimer (Timer)", "One Shot ON, Wait Time irrelevant (set from code via bonus_spawn_delay)"),
  treeLine(1, "Player (Area2D)", "<- player.gd, groups: none needed (identified by `as Player` casts, not a tag). Monitoring ON, Monitorable ON - these are properties of Player's own Area2D root, not the CollisionShape2D child underneath it"),
  treeLine(2, "Sprite2D"),
  treeLine(2, "CollisionShape2D"),
  treeLine(2, "FireAudio (AudioStreamPlayer)"),
  treeLine(2, "WalkingBeep (AudioStreamPlayer)", "separate from FireAudio, see the Known Gotchas note below"),
  treeLine(1, "HUD (CanvasLayer)", "<- hud.gd"),
  treeLine(2, "ScoreLabel, LivesLabel, WaveLabel (Label)"),
  treeLine(1, "BannerLabel (Label, own CanvasLayer or same one as HUD)", "assigned to GameManager's banner_label export"),
  treeLine(1, "PowerUpSpawner (NEW)", "<- power_up_spawner.gd"),
  treeLine(1, "FormationController (NEW)", "<- formation_controller.gd"),
  treeLine(1, "Shield_1, Shield_2, Shield_3 (NEW)", "<- shield.gd  (3 separate placed instances, not spawned)"),
  treeLine(2, "Sprite2D, CollisionShape2D (Area2D)", "one of each, under every Shield"),
  p(" "),
  p("Enemy.tscn, Bullet.tscn, Explosion.tscn, and PowerUp.tscn are PackedScenes, not nodes placed in the main scene - they only exist as .tscn files and get instantiate()'d at runtime. Each one is its own small scene tree, shown below the same way as the Main Scene above.", { italics: true, color: "555555" }),

  h1("Scene Tree - Enemy.tscn"),
  treeLine(0, "Enemy (Area2D)", "<- enemy.gd   Monitoring ON, Monitorable ON"),
  treeLine(1, "Sprite2D"),
  treeLine(1, "CollisionShape2D"),

  h1("Scene Tree - Bullet.tscn"),
  treeLine(0, "Bullet (Area2D)", "<- bullet.gd   Monitoring ON, Monitorable ON"),
  treeLine(1, "Sprite2D"),
  treeLine(1, "CollisionShape2D"),

  h1("Scene Tree - Explosion.tscn"),
  treeLine(0, "Explosion (Node2D)", "<- explosion.gd   no collision needed - it's purely visual"),
  treeLine(1, "Sprite2D"),

  h1("Scene Tree - PowerUp.tscn"),
  treeLine(0, "PowerUp (Area2D)", "<- power_up.gd   Monitoring ON, Monitorable ON"),
  treeLine(1, "Sprite2D"),
  treeLine(1, "CollisionShape2D"),

  p("All four PackedScene roots are Area2D except Explosion - nothing in this game uses solid/physical collision, so there's no need for RigidBody2D or CharacterBody2D anywhere, Player included.", { italics: true, color: "555555" }),

  h1("Node Field Wiring, By Script"),
  p("Every @export field below needs something assigned in the Inspector before the game will run - an empty (null) export shows as \"None\" and fails the same way every time: a null-reference error the moment that field is first read.", { italics: true, color: "555555" }),

  h2("GameManager (game_manager.gd)"),
  table(["Field", "What to assign"], [3200, 6160], [
    ["spawner", "The EnemySpawner node"],
    ["formation_controller", "The FormationController node - if left unassigned, the wave-2+ speed reset on restart silently won't happen. Don't skip this one."],
    ["banner_label", "The BannerLabel node - drives the title/win/lose/wave-message text"],
    ["sfx_player", "A shared AudioStreamPlayer node (anywhere in the scene) - one-shot sounds swap its `stream` and call `play()`"],
    ["life_lost_sound / game_over_sound / game_start_sound / win_sound / wave_clip", "Each an AudioStream resource (import an .ogg/.wav and drag it in)"],
  ]),

  h2("EnemySpawner (enemy_spawner.gd)"),
  table(["Field", "What to assign"], [3200, 6160], [
    ["enemy_scene", "Enemy.tscn"],
    ["bonus_spawn_delay", "Default 0.75 is fine to start"],
    ["BonusTimer (child node)", "Must be named exactly \"BonusTimer\" (the script finds it via $BonusTimer) - One Shot checked ON in the Inspector"],
  ]),

  h2("Enemy.tscn (enemy.gd)"),
  table(["Field", "What to assign"], [3200, 6160], [
    ["explosion_scene", "Explosion.tscn"],
    ["flash_texture", "The white/neutral variant of the enemy sprite - used both for the hit-flash AND as the bonus enemy's base texture (see enemy_spawner.gd's note on why it has to be white, not the baked-color normal texture)"],
    ["speed / point_value", "Leave at the script defaults (1.5 / 10) - EnemySpawner overwrites both per-spawn"],
  ]),

  h2("Bullet.tscn (bullet.gd)"),
  table(["Field", "What to assign"], [3200, 6160], [
    ["hit_sound", "An AudioStream resource"],
    ["speed", "Default 6.0 is fine to start"],
  ]),

  h2("Player (player.gd)"),
  table(["Field", "What to assign"], [3200, 6160], [
    ["bullet_scene", "Bullet.tscn"],
    ["fire_audio", "The Player's FireAudio child node"],
    ["sprite_default / sprite_left / sprite_right / sprite_up / sprite_down", "All five - the directional sprite swap has no fallback if one is missing"],
    ["walking_beep", "The Player's WalkingBeep child node - must be a SEPARATE AudioStreamPlayer from fire_audio, not the same one shared between both (sharing one would cut off whichever sound started playing first every time the other one fires)"],
    ["x_boundary / y_boundary", "Defaults 8 / 4.5 define the visible play area - see the camera note below before changing either"],
  ]),

  h2("FormationController (formation_controller.gd)"),
  table(["Field", "What to assign"], [3200, 6160], [
    ["move_speed / max_move_speed / speed_ramp_per_edge / step_down / x_boundary", "Defaults (4.5 / 7 / 1.2 / 0.5 / 8) are already tuned by feel - start here and adjust if a wave's pacing doesn't feel right"],
    ["bonus_speed_multiplier", "Default 1.8 - how much faster the bonus enemy marches than everyone else in its group. Raise it if the bonus enemy isn't passing the regular row by roughly the midpoint of a typical wave; lower it if it's passing almost immediately."],
  ]),

  h2("Shield_1 / Shield_2 / Shield_3 (shield.gd)"),
  table(["Field", "What to assign"], [3200, 6160], [
    ["hits_remaining", "Default 3"],
    ["damage_colors", "An Array[Color] sized ONE LESS than hits_remaining (e.g. hits_remaining = 3 means 2 colors) - brightest/least-damaged first"],
    ["Sprite2D.Modulate (undamaged color)", "Not a shield.gd field - a plain Inspector property on each Shield's Sprite2D child. The shield's STARTING/full-health color is whatever Modulate is set to here (shield.gd's _ready() captures it as _starting_color and restores it on reset) - damage_colors only covers what happens AFTER a hit. Set to Green for the first (undamaged) color, matching the Unity version's own cube-material color choice."],
  ]),

  h2("PowerUpSpawner (power_up_spawner.gd)"),
  table(["Field", "What to assign"], [3200, 6160], [
    ["power_up_scene", "PowerUp.tscn"],
    ["min_interval / max_interval", "Defaults 8 / 15 are fine to start"],
  ]),

  h2("PowerUp.tscn (power_up.gd)"),
  table(["Field", "What to assign"], [3200, 6160], [
    ["fall_speed", "Default 1.0 is fine to start"],
  ]),

  h2("HUD (hud.gd)"),
  table(["Field", "What to assign"], [3200, 6160], [
    ["score_label / lives_label / wave_label", "The three Label nodes under HUD"],
  ]),
  p("Positioning these three, plus GameManager's banner_label, is pure Control-node layout (Position/Size/Scale/Alignment in the Inspector) - hud.gd and game_manager.gd only ever set each Label's .text, never its position. Left at Godot's default anchor, all four tend to land stacked in the top-left corner with too little spacing, overlapping each other and unreadable. Confirmed working values for a 1280x720 viewport (Robert's own build, after the camera/scale fixes above):", { italics: true, color: "555555" }),
  table(["Label", "Position", "Size", "Scale", "Alignment", "Font Color"], [1600, 1700, 1500, 1500, 2000, 1060], [
    ["ScoreLabel", "0, 0", "40, 25", "1.5, 1.5", "Left, Top", "Yellow"],
    ["WaveLabel", "500, 0", "51, 25", "1.5, 1.5", "Center, Top", "Yellow"],
    ["LivesLabel", "1000, 0", "40, 25", "1.5, 1.5", "Right, Top", "Yellow"],
    ["BannerLabel", "0, 200", "385, 50", "3.0, 3.0", "Center, Center", "Yellow"],
  ]),
  p("BannerLabel's much larger Scale (3.0 vs 1.5) is what makes title/win/lose/wave-start text read as a banner rather than body text - if your own viewport size differs from 1280x720, treat these as proportions to scale from rather than exact pixel values to reuse as-is.", { italics: true, color: "555555" }),

  h1("Input Map (Project Settings > Input Map)"),
  p("Two actions this code reads by name - neither exists in a fresh Godot project by default except the first, which is already bound to Space but worth confirming.", { italics: true, color: "555555" }),
  table(["Action", "Bind to", "Read by"], [2200, 2600, 4560], [
    ["ui_select", "Space (already bound by default in a fresh project - confirm it's still there, it's easy to accidentally remove while editing the Input Map)", "game_manager.gd (start the game), player.gd (fire)"],
    ["restart", "R - add this action yourself, it does not exist by default", "game_manager.gd (restart after a win/loss)"],
  ]),

  h1("Camera & Play Area Calibration"),
  p("Every script in this project (Player's x_boundary/y_boundary clamp, EnemySpawner's spawn spread, FormationController's x_boundary) assumes the ENTIRE visible play area spans only 16 world units wide by 9 tall (x_boundary 8, y_boundary 4.5 - half-extents). At Godot's default of 1 world unit = 1 pixel and Camera2D's default Zoom of (1, 1), that's a play area 16x9 PIXELS - a speck in the corner of the screen, with everything else happening within a few pixels of it (easy to misread as everything being stuck at the same spot). Camera2D's Zoom is what fixes this, and a SMALLER zoom value makes it WORSE, not better - in Godot, zoom values below (1, 1) zoom OUT (show MORE of the world, shrinking everything further), and values above (1, 1) zoom IN (show LESS of the world, magnifying everything) - confirmed directly against a real build. The formula: zoom = (viewport_height / 2) / y_boundary. For a 1280x720 viewport, that's 360 / 4.5 = 80 (and the x side agrees: 640 / 8 = 80, since 8:4.5 matches 1280:720's aspect ratio exactly). Set Camera2D's Zoom to (80, 80) - both X and Y - as the starting point, then confirm by running the game and checking the Player can reach every edge with no visible gap and no clipping off-screen. If your project uses a different viewport size, recompute zoom from the formula above rather than reusing 80 as-is.", { italics: true, color: "B00020" }),
  p("Known failure mode if this is set wrong (confirmed during Robert's own build): with Zoom left at its default (1, 1), EVERY moving object - Player, enemies, the formation, shields - still moves with mathematically correct position values the whole time, but the actual on-screen displacement is a few pixels at most, making everything look like it's frozen in place or all collapsed on top of each other near screen center. Setting Zoom to a value SMALLER than (1, 1) makes this worse (shrinks everything further), not better - the fix needs a LARGER zoom, not a smaller one. If you're seeing the frozen/collapsed symptom, check this zoom value before suspecting anything in the gameplay scripts themselves - a real paste-into-the-project test found this exact wrong setup here first.", { italics: true, color: "555555" }),

  h1("Sprite Scale - the Other Half of This, Easy to Miss"),
  p("Camera Zoom alone is not enough, and setting it correctly (above) can make this WORSE-looking before it's fixed: Godot has no automatic \"pixels per unit\" conversion the way Unity's sprite importer does (Unity's default of 100 pixels per unit quietly shrinks a 128px sprite down to about 1.28 Unity units on its own). A Godot Sprite2D with no Scale set renders its texture at literally 1 texture pixel = 1 world unit - so a 128px-wide sprite isn't small in this world, it's 128 world units wide, roughly EIGHT TIMES the entire 16-unit play area on its own. Combined with Zoom (80, 80) from above, an unscaled 128px sprite would span 128 x 80 = 10,240 screen pixels - a solid wall of color is exactly what being this close to one oversized sprite looks like, confirmed during a real build.", { italics: true, color: "B00020" }),
  p("The fix: set Scale so each texture's native pixel size maps to roughly ONE world unit (sensible given enemies are spaced 2 units apart in enemy_spawner.gd - a ~1-unit-wide enemy leaves a visible gap between neighbors, matching a classic invaders-style layout). Formula: Scale = 1 / (the texture's native pixel width). For this project's 128px sprites (Player, Enemy, Bullet, Shield, PowerUp), that's Scale = (0.0078, 0.0078). For the 96px Explosion sprite, that's Scale = (0.0104, 0.0104).", { italics: true, color: "B00020" }),
  p("Set this ONCE on each PackedScene's ROOT node (Enemy.tscn's root Area2D, Bullet.tscn's root, Explosion.tscn's root, PowerUp.tscn's root, Player's root in Main, each placed Shield) - NOT on the child Sprite2D or CollisionShape2D individually. Godot's 2D transform hierarchy composes parent and child scale together for both rendering AND physics (a CollisionShape2D's effective world-space size is computed from its full transform chain, not just its own local scale), so scaling the root cascades correctly to both children automatically. Leave every Sprite2D and CollisionShape2D at its own default Scale (1, 1) and let the root do all the work - setting Scale on both the root AND a child multiplies the two together, shrinking it far more than intended.", { italics: true, color: "B00020" }),
  p("This also fixes a bug that looks unrelated but has the same root cause: if Bullet's CollisionShape2D was ever sized/placed assuming the OLD (unscaled) world, it's still physically enormous relative to the corrected ~1-unit world once Zoom is fixed - easily large enough to overlap every Enemy on screen at once the instant a bullet spawns, destroying all of them in a single shot and despawning the bullet before it's rendered even one visible frame of travel. Scaling the whole Bullet root down shrinks its collision shape along with its sprite, fixing both the invisible-bullet symptom and the one-shot-kills-everyone symptom together.", { italics: true, color: "555555" }),
  p("Object scale (how big a thing IS in the world) and camera zoom (how many screen pixels ONE world unit occupies) are two separate, independent settings that multiply together in the final result - this project needs both set correctly, not just one. Scale decides size; Zoom decides magnification.", { italics: true, color: "555555" }),

  h1("Known Gotchas"),
  bullet("Exported-field \"stuck value\": once a node is placed in a scene and its @export values saved, changing a script's default does NOT retroactively update that node's already-serialized Inspector values. If a value ever seems to not match what the .gd file says, open that node's Inspector and check what it ACTUALLY shows - it may still be holding an older value. Either type the new value in by hand, or right-click the property and choose Revert to revert it to the script's current default."),
  bullet("Coordinate sign: Godot's 2D Y axis increases DOWNWARD. If something seems to move the \"wrong\" way vertically after an edit, check the sign on that line before assuming the logic is wrong - see the Complete Codebase's \"Design Notes Worth Knowing Up Front\" section for the full list of places this matters."),
  bullet("One script per node: Godot will silently let you drag a second script onto a node's Script property, REPLACING the first rather than adding to it, with no warning. If Player ever seems to stop firing or stop moving after an edit, confirm player.gd (not something else) is still the one script attached."),
  bullet("Timer child node naming: enemy_spawner.gd finds its bonus-spawn Timer via $BonusTimer, an exact, case-sensitive name match. Renaming that child node (even just a casing change) breaks the lookup with a null-reference error the next time a bonus wave spawns, not immediately on scene load - easy to miss until Wave 2 specifically."),
  bullet("@export fields can be janky about showing up in the Inspector at all - if a script has a typo anywhere in it (even in an unrelated line), Godot may silently fail to display some or all of that script's @export fields in the Inspector, with no error shown. If an export field you KNOW is in the script just isn't there, don't assume you misread the code - first fix any typo/syntax issue in the script, then (if the field still doesn't appear) try clicking into another field and typing a harmless extra space, which often forces the Inspector to re-scan and the missing field to reappear; remove the stray space afterward once it does."),
  bullet("\"This resource is external to the scene. Left-click to make it unique\" - do NOT click this / do NOT make an assigned resource unique, for any @export PackedScene, Texture, or similar field in this project. Clicking it creates a separate, frozen, in-memory COPY of that resource, disconnected from the real file on disk - every future edit to the original .tscn/.png/etc. stops reaching that field, silently, with no warning that it happened. Leave every such field as a plain External reference (the normal, default state after dragging a file in from the FileSystem dock). If a field was accidentally made unique, the fix is to clear it and drag the original file back in fresh."),
  bullet("Group membership and _ready() order: enemy.gd and shield.gd both call add_to_group() in their own _ready(). If an Enemy or Shield is ever placed directly in the editor (rather than spawned/instantiated at runtime) and doesn't show up in a group-based query, confirm _ready() actually ran for it - a node added to the tree with add_child() the same frame it's queried might not have had _ready() called yet, since that's deferred to the next idle frame unless add_child() is called with force_readable_name or the node is added before the frame's process step."),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Setup Guide - Godot (GDScript)") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("Godot_Setup_Guide.docx", buffer);
  console.log("done");
});
