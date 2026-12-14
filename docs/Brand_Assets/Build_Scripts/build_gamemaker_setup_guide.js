const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, ShadingType, Table, TableRow, TableCell, BorderStyle, WidthType, VerticalAlign } = require("docx");
const brand = require("./brand.js");

function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] }); }
function h2(text) { return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] }); }
function h3(text) { return new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(text)] }); }
function p(text, opts = {}) { return new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text, ...opts })] }); }
function bullet(text, level = 0) { return new Paragraph({ numbering: { reference: "bullets", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }
function mono(text) { return new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text, font: "Consolas", size: 20 })] }); }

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
  ...brand.titleBlock("GameMaker (GML) - Editor Setup Guide", "Companion to the Complete Codebase - Semester 1 Capstone"),
  p("The code alone won't run - the room, objects, sprites, and sounds all need to be built by hand first. This document covers that setup, organized the same way the Unity and Godot Setup Guides are, so all three stay easy to cross-reference. Written for GameMaker's modern scripting workflow (GMS 2.3+) and assumes the Script-coding editor, not Drag-and-Drop."),

  h1("Room Layout"),
  p("One room (\"Room1\" or similar) holds every persistent object below, placed once. Everything else (Enemy, Bullet, Explosion, PowerUp) is created at runtime via instance_create_layer() and never placed in the room directly.", { italics: true, color: "555555" }),
  mono("Room1"),
  mono("  obj_game_manager      (persistent ON)"),
  mono("  obj_enemy_spawner     (persistent ON)"),
  mono("  obj_formation_controller (persistent ON)  (NEW)"),
  mono("  obj_power_up_spawner  (persistent ON)  (NEW)"),
  mono("  obj_hud               (persistent ON)"),
  mono("  obj_player"),
  mono("  obj_shield  x3        (Shield_1, Shield_2, Shield_3 - NEW, pre-placed, NOT persistent, NOT spawned)"),
  p(" "),
  p("\"Persistent\" (a checkbox on the instance, in the room editor's instance properties, or on the object itself) keeps that instance alive across a room restart - without it, GameMaker would destroy and never recreate these on scr_reset_game(), since this project only has the one room and never actually leaves/re-enters it. The three Shield instances are deliberately NOT persistent - they're pre-placed, not spawned, same as the Unity/Godot versions, and scr_reset_shield() (not persistence) is what puts each one back to its starting state.", { italics: true, color: "B00020" }),
  p("Placing obj_player and the 3 obj_shield instances: type their exact room X/Y position - don't drag them by eye to \"look centered\" in the Room Editor's canvas. This project's room X/Y coordinates ARE literal screen pixels (pixel-native - see the Camera section below), running from (0, 0) at the top-left corner to (1600, 900) at the bottom-right - so an instance dragged to look centered in the full Room Settings canvas (1366 x 768 by default, a different, unrelated size - see the Camera section) lands at the wrong spot relative to what the camera actually shows. Click each placed instance, open its Instance properties, and type these exact values into its X/Y fields: obj_player at (800, 450) - dead center; the 3 obj_shield instances at (400, 600), (800, 600), and (1200, 600) - a line between the Player and the Enemy spawn row, spread evenly across the play area's width the same way EnemySpawner spaces enemies. Known failure mode if this step is skipped (confirmed on a real build): Player (or a Shield) is placed somewhere off in the room's large pixel canvas, FAR outside the 1600x900 camera window - it's still there and still behaves correctly, just invisible, off in a corner of the room the camera never shows.", { italics: true, color: "B00020" }),
  p("obj_hud, obj_formation_controller, AND obj_power_up_spawner ALL need to actually be placed as instances in the room, not just exist as objects in the Asset Browser - easy to miss on all three since none of them needs a specific position (anywhere in the room works; obj_formation_controller/obj_power_up_spawner near the top-left corner, out of the way, is a reasonable spot) or has a visible sprite to drag around. Known failure mode if obj_hud is missing: everything else plays correctly (title screen, wave banners, win/lose text, all of which are obj_game_manager's own Draw GUI Event) but the permanent Score/Lives/Wave readout never appears at all, since that's a completely separate object with its own Draw GUI Event that simply never runs if the instance doesn't exist. Known failure mode if obj_formation_controller is missing: every wave behaves like an odd-numbered (lane-descent) wave, since scr_formation_mode_active() being true does nothing on its own if there's no obj_formation_controller instance actually running the Step Event that reads it - even-numbered waves will silently never march in formation. Known failure mode if obj_power_up_spawner is missing (confirmed on a real build): no power-up ever drops, for the entire game, with no error of any kind - its Step Event (the only thing that ever calls instance_create_layer(..., obj_power_up)) simply never runs, and nothing else in the project depends on or checks for its existence.", { italics: true, color: "B00020" }),

  h1("Room Viewport & Camera Setup"),
  p("Read this BEFORE pressing Play for the first time.", { bold: true, color: "B00020" }),
  p("This project is PIXEL-NATIVE: every script's coordinates (Player's x_boundary/y_boundary, EnemySpawner's spawn spread, FormationController's x_boundary, and so on) are literal screen pixels directly, running from (0, 0) at the top-left corner of the play area to (1600, 900) at the bottom-right - there's no separate \"world unit\" concept to convert, and no per-sprite instance scale to calibrate. This is a deliberate engine-specific choice: GameMaker (like Godot) treats room/instance coordinates as pixels by default, so working directly in pixels is the more natural fit here, unlike Unity's meter-oriented convention which the Unity and Godot versions of this same project instead follow with a small -8..+8 world-unit scale. If you're cross-referencing against the Unity or Godot Setup Guide, keep this difference in mind - the actual numbers won't match between engines, only the underlying logic will.", { italics: true, color: "B00020" }),
  bullet("Room's Viewports and Cameras (select the Room in the Asset Browser, its Inspector panel has a \"Viewports and Cameras\" section): check Enable Viewports. Leave Viewport 0's Camera Properties (Width/Height AND X Pos/Y Pos) at whatever they currently show - don't try to set them here at all; the Complete Codebase's obj_game_manager Create Event sets the camera's size and position in code instead: camera_set_view_size(view_camera[0], 1600, 900); camera_set_view_pos(view_camera[0], 0, 0);, run once at the very start of its Create Event. Set Viewport Properties to your target window resolution, e.g. 1280 x 720 - this is the real on-screen window size in actual pixels, and is very likely already correct by default; GameMaker scales the 1600x900 camera view down to fit this window automatically (a uniform 0.8x scale-down at 1280x720, with no stretching since both axes scale by the same amount), so the window doesn't need to match 1600x900 exactly. Room Settings' own Width/Height (the room/level's overall canvas size, shown separately near the top of the same Inspector panel) is unrelated to this fix and doesn't need to change."),
  bullet("No instance scale (image_xscale / image_yscale) needed anywhere: every sprite's native pixel size already reads correctly at this project's 1600x900 scale, so Enemy/Bullet/Player/Power-Up/Shield/Explosion all use GameMaker's own default scale of 1 - nothing to set in any Create Event, and nothing to set per-instance on Shield in the Room Editor either. (If you're used to the Unity/Godot versions of this project, or an older copy of this Setup Guide, you may recall a 0.0078/0.0104 scale-down step here - that was specific to the old -8..+8 world-unit convention and no longer applies.)"),
  p("Known failure modes (confirmed on real builds): if Enable Viewports was never checked, or obj_game_manager wasn't placed in the Room at all (so its Create Event, and the camera_set_view_size/camera_set_view_pos calls inside it, never run), everything moves with mathematically correct position values the entire time but renders a few pixels across in the corner of the room - the camera is still showing the room's full, un-adjusted pixel space. And if the camera's size/position gets set correctly but the Player/Enemies still appear confined to one corner of the screen rather than using its full width/height - while HUD/banner text (which draws in a separate GUI-pixel space, unaffected by any of this) looks correctly centered - double check the EXACT values obj_game_manager's Create Event is passing to camera_set_view_size/camera_set_view_pos match this bullet's code above (1600, 900 and 0, 0) rather than trying to fix this by editing the Room Editor's own Camera Properties fields, which this project deliberately leaves alone. In every case, the underlying game logic was never actually broken.", { italics: true, color: "555555" }),

  h1("Object List & Parenting"),
  table(["Object", "Sprite", "Collision Mask Needed?", "Script Events"], [2000, 2000, 1800, 3560], [
    ["obj_game_manager", "None (no sprite needed)", "No", "Create, Begin Step, Step, Draw GUI"],
    ["obj_enemy_spawner", "None", "No", "Create, Step (via scr_spawn_enemies/scr_clear_enemies), Alarm 0"],
    ["obj_enemy", "spr_enemy_red (or similar)", "Yes", "Create, Step, Alarm 1/2/3"],
    ["obj_bullet", "spr_bullet", "Yes", "Create, Step, Collision (obj_enemy)"],
    ["obj_explosion", "spr_explosion", "No", "Create, Step, Alarm 0"],
    ["obj_player", "spr_player_default (+ 4 directional)", "Yes", "Create, Step, Alarm 0"],
    ["obj_hud", "None", "No", "Draw GUI"],
    ["obj_shield", "spr_shield", "Yes", "Create, Collision (obj_enemy)"],
    ["obj_power_up", "spr_power_up", "Yes", "Create, Step, Collision (obj_player)"],
    ["obj_power_up_spawner", "None", "No", "Create, Step"],
    ["obj_formation_controller", "None", "No", "Create, Step"],
  ]),
  p("No object needs a parent object for this project - every behavior lives directly on its own object. \"Collision Mask Needed\" means that object needs a Collision Mask set (from its sprite, in the Sprite editor, or a custom mask on the object) for GameMaker's Collision Events to fire at all - an object with Solid-style precise-per-pixel-off and no mask simply never triggers a Collision Event.", { italics: true, color: "555555" }),

  h1("Required Sprites & Sounds"),
  table(["Asset", "Used by"], [3200, 6160], [
    ["spr_enemy_red (baked-color)", "obj_enemy's default sprite_index - the striped-row coloring is a tint (image_blend) on top of this"],
    ["spr_enemy_white (white/neutral)", "obj_enemy's flash sprite (scr_handle_hit) AND the bonus enemy's base sprite (see obj_enemy_spawner's Alarm 0 note - a blend tint can't turn a baked-color sprite gold, only a white one)"],
    ["spr_bullet, spr_explosion, spr_power_up, spr_shield", "Their matching objects"],
    ["spr_player_default / spr_player_left / spr_player_right / spr_player_up / spr_player_down", "obj_player's directional sprite swap"],
    ["fnt_banner, fnt_hud", "obj_game_manager's title/win/lose banner and obj_hud's score/lives/wave text, respectively - size fnt_banner noticeably larger (roughly 36-48pt) than fnt_hud (roughly 16-20pt) so the banner reads as a big announcement, not body text. Font size is a property of the font ASSET itself, not something set in code."],
    ["snd_game_start, snd_game_over, snd_win, snd_wave_clear, snd_life_lost, snd_shoot, snd_hit, snd_walking_beep", "Referenced directly by name throughout - no wiring step needed, see the note below"],
  ]),
  p("Unlike the Unity/Godot versions, sounds here don't need to be dragged into any field - audio_play_sound(snd_shoot, ...) and similar calls reference the sound ASSET directly by its resource name, so simply naming a sound asset exactly as the code expects (snd_shoot, snd_hit, etc.) is the entire wiring step. Get the names right and there's nothing left to assign.", { italics: true, color: "555555" }),
  p("Each Shield instance's STARTING/undamaged color is a plain Image > Blend property on that instance, set in the Room Editor - not a script field (obj_shield's Create Event captures whatever image_blend already is as starting_blend, and restores it on reset; damage_colors only covers what happens AFTER a hit). Set each Shield's Blend to Green for the undamaged color, matching the Unity version's own cube-material choice.", { italics: true, color: "555555" }),

  h1("Object Variable Defaults"),
  p("Each Create Event in the Complete Codebase sets its own defaults directly in code (move_speed = 450;, and so on) - there's no separate Inspector step the way Unity/Godot need, since GML's Create Event IS where defaults live. If you want a value editable per-instance without touching code (the closest GameMaker equivalent to an Inspector field), add it as a Variable Definition on the object (Object Editor > Variable Definitions) with the same name and default - this exposes it in the Room Editor's instance properties for that specific placed instance, useful mainly for obj_shield (if you ever want one Shield tougher than the others) and not needed anywhere else in this project.", { italics: true, color: "555555" }),

  h1("Known Gotchas"),
  bullet("Object name collisions with GameMaker built-ins: GameMaker reserves certain variable names on every instance (speed, direction, x, y, image_blend, and others, since every instance already has motion/physics built in). The Complete Codebase deliberately uses speed_y instead of speed on obj_enemy for exactly this reason - using the built-in `speed` directly would silently also apply GameMaker's own built-in per-step movement in whatever `direction` the instance happens to have, compounding with the code's own explicit y += speed_y * delta_time line in a way that's very confusing to debug. Don't \"clean up\" speed_y back to speed."),
  bullet("Collision Events need BOTH objects to have a usable collision mask. If obj_bullet and obj_enemy never seem to collide no matter how directly they overlap, check both sprites have Collision Mask set to something other than \"No Collision\" in the Sprite editor."),
  bullet("Alarms are per-instance and step-based, not second-based - every alarm[n] = round(seconds * room_speed) line in the Complete Codebase relies on room_speed being set correctly in Room Settings (60 is the project default assumed throughout). Changing room_speed later will change how long every alarm-based delay (the bonus-enemy spawn, the hit-flicker, rapid-fire's duration) actually takes in real time, even though the code itself didn't change."),
  bullet("A broken Shield (hits_remaining reached 0) is still a fully alive, collidable instance with visible = false - it is NOT destroyed and NOT deactivated. If a Shield ever seems to silently \"eat\" an enemy that touches its old position after breaking, confirm the `if (broken) exit;` guard is still the very first line of its Collision Event - removing it is the single most likely way to reintroduce that bug."),
  bullet("`with (obj_x) { ... }` changes what `self`/unqualified variable names refer to inside the block - `other` inside that block refers back to whichever instance OPENED the with, not to obj_x. This trips up most students the first time they see it; obj_formation_controller's Step Event is the clearest example to study (every other.move_speed/other.x_boundary/other.step_down reference inside its `with (obj_enemy)` blocks is reaching back to the controller's own fields, not obj_enemy's)."),
  bullet("The built-in-name collision above isn't limited to speed/lives/score: obj_formation_controller's own +1/-1 sign flag for which way the group is marching is named move_direction, specifically NOT direction - GameMaker has its own built-in direction variable (the compass-angle field tied to its built-in automatic-motion system), and writing to a same-named custom variable silently collides with it. GameMaker auto-normalizes any value written to the real direction into the 0-360 range, so a plain direction *= -1 meant as a sign flip would silently become 359 instead of -1 - a bug that's very hard to spot since nothing errors, the value just isn't what the code expects. If you ever introduce your own +1/-1 direction-style field anywhere in this project (or any GameMaker project), check it against GameMaker's reserved instance variable list first (direction, speed, x, y, image_blend, and others) and pick a different name if it collides, the same way this project already does with speed_y instead of speed and move_direction instead of direction."),
  bullet("A renamed or deleted Sprite or Font asset doesn't always throw an obvious error. A renamed Sprite referenced by sprite_index = spr_whatever; surfaces as \"Variable obj_x.spr_whatever not set before reading it\" (GameMaker treats the unresolved name as an uninitialized instance variable rather than a missing-asset error, since it can't tell the two apart at the point that line runs) - confirmed on a real build when a Player sprite had been renamed. A renamed Font is sneakier still: draw_set_font(fnt_whatever); on an asset that no longer exists aborts the REST of that Draw GUI Event silently, which looks exactly like a missing instance rather than a renamed asset (confirmed on a real build: obj_hud's entire Score/Lives/Wave readout disappeared, while every other Draw GUI Event in the project - the title screen, win/lose text, wave banners - kept working fine, since those live on a completely different object's Draw GUI Event). If a UI element or sprite silently vanishes with no console error, check the exact asset name referenced in code against the exact name in the Asset Browser before assuming the object itself is missing from the room."),
  bullet("A spawned instance's variable can read as \"not set before reading it\" even though its Create Event DOES set it - if the Create Event's own value is only ever overwritten by whichever OTHER script spawned the instance (obj_enemy_spawner setting speed_y on every regular enemy, for instance), any code path that creates the same object WITHOUT going through that script (the bonus-enemy spawn in obj_enemy_spawner's Alarm 0 Event, confirmed on a real build) skips that overwrite - and if the Create Event itself never gave that variable a starting value at all, it stays genuinely undefined until something finally tries to read it, however much later that turns out to be. Give every variable a real default in its own Create Event, even one that's always expected to be overwritten immediately afterward - a cheap safety net against exactly this."),
  bullet("This project intentionally mixes two equivalent ways of writing a speed: a literal pixel/sec constant paired with a (delta_time / 1000000) divisor (obj_formation_controller, obj_game_manager, obj_explosion, obj_power_up_spawner), and a smaller, pre-conversion-looking constant paired with a (delta_time / 10000) or (delta_time / 300000) divisor instead (obj_enemy and obj_bullet use /10000; obj_player uses /300000). Both produce the exact same real-world pixels/sec - the divisor and the constant are just chosen as a matched pair. If you ever change ONE half of a pair (a divisor without its matching constant, or vice versa) without checking the other, the object's speed changes by whatever factor you just introduced, with no error of any kind - only a wrong-feeling speed at playtest."),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Setup Guide - GameMaker (GML)") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("GameMaker_Setup_Guide.docx", buffer);
  console.log("done");
});
