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
  ...brand.titleBlock("Scratch - Project Setup Guide", "Companion to the Complete Codebase - Semester 1 Capstone"),
  p("The blocks alone won't do anything until the sprites, costumes, sounds, variables, and broadcasts they depend on all exist first, with exactly the right names - Scratch has no separate \"compile\" step to catch a typo'd variable or broadcast name, so getting these names right the first time matters more here than in any of the other three engines. This document covers that setup, organized the same way the Unity, Godot, and GameMaker Setup Guides are, so all four stay easy to cross-reference."),

  h1("Stage Size - Why This Project Uses Scratch's Own 480x360, Not 1600x900"),
  p("Read this BEFORE building anything.", { bold: true, color: "B00020" }),
  p("Unlike the Unity/Godot versions (a small -8..+8 world-unit convention) or the GameMaker version (a pixel-native 1600x900 convention chosen specifically because GameMaker treats room coordinates as literal pixels), this project deliberately keeps Scratch's own built-in, non-adjustable 480-wide x 360-tall stage, with (0,0) at the CENTER - not the top-left - running from -240 to 240 across and -180 to 180 up and down. Scratch does not let a project resize its stage at all (unlike every other engine this course uses, where the camera/viewport size is a setting to choose), so there is no \"pixel-native vs. world-unit\" DECISION to make here the way there was for GameMaker - 480x360 center-origin is simply the only stage Scratch has. Every coordinate in the Complete Codebase (x_boundary = 230, the formation's 230/-230 edges, a power-up's y: 170 spawn row, and so on) is written directly against this fixed 480x360 center-origin space - there is no scale factor anywhere in this project, and none is needed.", { italics: true, color: "B00020" }),
  p("The practical effect, compared to the other three engines: Scratch's y axis increases UPWARD (center-origin, same sign convention as Unity, opposite of Godot/GameMaker's top-left-and-down), and x/y boundaries are written as a symmetric +/- value around the center (clamping to +/-230 and +/-170) rather than a 0-to-width/height range the way the GameMaker version's top-left-anchored clamp works. If you're cross-referencing against any other engine's Setup Guide, keep both of these differences in mind - the actual numbers and the clamp direction won't match, only the underlying logic will.", { italics: true, color: "555555" }),

  h1("Sprite List"),
  table(["Sprite", "Costumes Needed", "Clones Enabled?", "Scripts Live On"], [1700, 3200, 1500, 2960], [
    ["Player", "player-default, player-up, player-down, player-left, player-right", "No - one sprite, never cloned", "Create (green flag), forever (movement + firing), when I receive [rapid fire activated]"],
    ["Bullet", "bullet-normal, bullet-flash", "Yes", "when I start as a clone, forever"],
    ["Enemy", "enemy-normal (2 color variants for the striped rows - see the Costumes section below), enemy-flash, enemy-white/gold (the bonus enemy)", "Yes - PLUS one never-cloned original copy used as the formation referee (see the Complete Codebase's note)", "when I start as a clone, forever (clone movement), when green flag clicked + forever (ORIGINAL copy only), when I receive [formation hit edge] / [reset formation] / [clear enemies]"],
    ["Explosion", "explosion-1, explosion-2, explosion-3 (progressively larger)", "Yes", "when I start as a clone"],
    ["Shield1 / Shield2 / Shield3", "shield-full, shield-damaged, shield-critical", "No - 3 separate DUPLICATED sprites, not clones (see the Complete Codebase's note on why)", "when green flag clicked, forever, when I receive [shield absorbed hit] / [reset shields]"],
    ["PowerUp", "power-up", "Yes - PLUS one never-cloned original copy that owns the spawn timer", "when green flag clicked + forever (ORIGINAL copy only, spawn timer), when I start as a clone, forever (clone falling/pickup)"],
    ["Banner", "title, win, lose, wave-message (blank - see its own note)", "No", "when green flag clicked, when I receive [banner: show title] / [start game] / [wave cleared] / [reset game], when [has won?] > 0, when [has lost?] > 0"],
  ]),
  p("The Stage itself isn't a sprite, but it needs its own scripts too (every variable declaration and every [start game]/[enemy killed]/[enemy escaped]/[wave cleared]/[reset game] handler) - click the small Stage thumbnail, left of the sprite list, to open its own script area, the same place you'd open any sprite's.", { italics: true, color: "555555" }),

  h1("Building the 3 Shields - Duplicate, Don't Clone"),
  p("Build ONE Shield sprite completely first (all 3 costumes, both scripts, all the variables), test that it works, THEN right-click it in the sprite list and choose Duplicate - twice, to get Shield2 and Shield3. A duplicated sprite keeps an independent copy of everything (costumes, scripts, and its own \"for this sprite only\" variables) automatically - nothing needs to be rebuilt by hand on the copies. The only thing to change per copy is each one's own starting position: drag Shield1 to roughly x: -160, y: -40; Shield2 to x: 0, y: -40; Shield3 to x: 160, y: -40 - a line between the Player and the Enemy spawn row, spread evenly across the play area's width, the same spacing idea the other three engines' Setup Guides use (just at this project's own 480-wide scale). Known failure mode if Shield is built as a CLONE-based sprite instead (an easy mistake, since every other moving thing in this project IS clone-based): clicking the green flag wipes out anything a clone script created, so a clone-based \"Shield\" would need to be re-created by some script every single run rather than simply existing from frame one - functionally possible to work around, but fighting the tool rather than using it the way it's meant to be used here.", { italics: true, color: "B00020" }),

  h1("Variables Setup"),
  p("Scratch's \"Make a Variable\" dialog asks \"for all sprites\" or \"for this sprite only\" right when you create it - get this choice right the first time for each one; changing it later means deleting and recreating the variable, which also disconnects it from any script already using it.", { italics: true, color: "555555" }),
  table(["Variable", "Scope", "Starting Value"], [2600, 2600, 4160], [
    ["score, lives, wave, total waves, enemies remaining", "For all sprites", "0, 3, 1, 3, 5"],
    ["game started?, game active?, has won?, has lost?", "For all sprites", "0 (used as booleans - see Known Gotchas)"],
    ["wave message timer", "For all sprites", "0"],
    ["formation active?, formation direction, formation speed, formation max speed, formation step down, formation edge flipped this tick?", "For all sprites", "0, 1, 15, 23, 5, 0"],
    ["last kill points", "For all sprites", "0 (this project's substitute for a broadcast parameter - see the Complete Codebase's note)"],
    ["am I the original?", "For this sprite only (Enemy AND PowerUp both need their own copy of this one)", "0"],
    ["fire cooldown max, fire cooldown, bullet y offset, move speed, x boundary, y boundary", "For this sprite only (Player)", "0.2, 0, 20, 4, 230, 170"],
    ["rapid fire original", "For this sprite only (Player)", "0"],
    ["move speed, flash timer", "For this sprite only (Bullet)", "10, 0.1"],
    ["speed, point value, is bonus?, bonus direction, being destroyed?", "For this sprite only (Enemy)", "3, 10, 0, 1, 0"],
    ["hits remaining, broken?", "For this sprite only (each Shield copy gets its own)", "3, 0"],
    ["time until next, fall speed", "For this sprite only (PowerUp)", "random 8-15, 3"],
  ]),

  h1("Broadcasts Setup"),
  p("Create each of these once (the \"New message\" option at the bottom of any broadcast block's dropdown) - the exact spelling has to match everywhere it's used, the same way a variable name does.", { italics: true, color: "555555" }),
  table(["Broadcast", "Sent By", "Received By"], [2400, 3400, 3560], [
    ["start game", "(wire this to a \"when space key pressed\" script on the Stage, gated on not game started? - see Known Gotchas)", "Stage, Banner"],
    ["spawn wave", "Stage", "(the actual spawning loop lives on the Stage's own [spawn wave] handler, following the Complete Codebase's scr_spawn_enemies logic - creating enemy clones and setting their speed/point value/costume immediately after)"],
    ["enemy killed", "Enemy (on a hit), Shield (on absorbing a hit)", "Stage"],
    ["enemy escaped", "Enemy", "Stage"],
    ["wave cleared", "Stage", "Stage, Banner"],
    ["reset game", "Stage (on R press)", "Stage, Banner, Enemy (indirectly, via [clear enemies]), Shield (via [reset shields]), Enemy-original (via [reset formation])"],
    ["clear enemies", "Stage's [reset game] handler", "Enemy (every clone AND the original - see its note on why deleting the original is harmless)"],
    ["reset shields", "Stage's [reset game] handler", "Shield1, Shield2, Shield3"],
    ["reset formation", "Stage's [reset game] handler", "Enemy (original copy only)"],
    ["formation hit edge", "Enemy (whichever regular clone notices the edge first this tick)", "Enemy (every copy - the debounce flag keeps only the first one each tick from actually changing anything)"],
    ["bullet hit", "Bullet (on touching an Enemy)", "(informational only in this project's current design - the Enemy clone detects the same touch independently from its own side; kept as a broadcast anyway so a future lesson extension, like a hit-counter achievement, has somewhere to listen in)"],
    ["rapid fire activated", "PowerUp (on touching Player)", "Player"],
    ["banner: show title", "Stage", "Banner"],
  ]),

  h1("Costumes & Sounds"),
  table(["Asset", "Used By"], [3200, 6160], [
    ["player-default / -up / -down / -left / -right", "Player's directional costume swap"],
    ["bullet-normal, bullet-flash", "Bullet - flash is the brighter/larger starting costume, normal is what it settles to after 0.1s"],
    ["enemy-normal (paint 2 color variants and alternate which one a newly spawned clone starts on, for the striped-row look), enemy-flash, enemy-white/gold", "Enemy - enemy-white/gold is also the bonus enemy's base costume (same reasoning as the GameMaker version's spr_enemy_white: a plain color costume can't be recolored brighter by any built-in Scratch effect, so the bonus enemy needs its own distinct gold costume painted directly, not a tint)"],
    ["explosion-1, explosion-2, explosion-3", "Explosion's 3-frame grow-and-fade animation"],
    ["shield-full, shield-damaged, shield-critical", "Each Shield sprite's damage state"],
    ["power-up", "PowerUp"],
    ["title, win, lose, wave-message (blank)", "Banner - see the Complete Codebase's note on why wave-message is the one state set with a \"say\" block instead of a dedicated costume"],
    ["game start, game over, win, wave clear, life lost, shoot, hit", "Referenced by name in \"play sound [x]\" blocks throughout - get each sound's exact name right in the Sounds tab, the same wiring-by-name convention the GameMaker version uses"],
  ]),

  h1("Known Gotchas"),
  bullet("Scratch has no boolean variable type - every ?-named variable in this project (game active?, has won?, is bonus?, broken?, and so on) is a plain number variable holding 0 or 1 by convention. An \"if <(has won?)>\" block works correctly with a 0/1 number (0 reads as false, any nonzero value reads as true) but \"if <(has won?) = 1>\" is clearer for anyone unfamiliar with that convention and works identically - either is fine, just be consistent."),
  bullet("\"when [has won?] > 0\" and similar variable-threshold hat blocks fire exactly once, the instant the value crosses the threshold - not continuously while it's true, and not again if the value is set back to the same true value a second time without first dropping back to 0 in between. scr_reset_game's \"set [has won?] to 0\" is what re-arms this hat block for the next win, not anything about the hat block itself."),
  bullet("Clones have a hard ceiling: Scratch allows at most 300 clones alive at once, project-wide, shared across every clone-based sprite together (Bullet + Enemy + Explosion + PowerUp all draw from the same 300). This project's normal play never comes close, but a script that creates clones in a loop with no delay (a typo'd forever-loop spawn, for instance) can silently hit the ceiling and stop creating any more clones at all, with no error shown - if something stops spawning partway through testing, check for a runaway clone-creation loop before assuming the spawn logic itself is wrong."),
  bullet("Every \"for this sprite only\" variable is automatically per-clone the instant a clone exists, but the ORIGINAL (non-cloned) sprite still has its own copy too, shared by nothing else - this is exactly what the \"am I the original?\" trick on Enemy and PowerUp depends on, and it's also why that variable has to be \"for this sprite only\", never \"for all sprites\" (a global version would be one shared value, not a separate true/false per copy)."),
  bullet("\"touching [Sprite]?\" checks actual drawn (non-transparent) pixels of the CURRENT costume, not a bounding box - a costume with a lot of transparent padding around the actual art can fail to register a touch that looks like it should have connected, or a tightly-cropped costume can register a touch sooner than expected. If collisions feel slightly off compared to what they look like on screen, check each costume's padding in the Paint editor before assuming the detection logic is wrong."),
  bullet("Broadcast and variable names are matched by exact text, with no autocomplete warning for a near-miss - \"enemy killed\" and \"enemy Killed\" are two completely different, silently-coexisting broadcasts to Scratch. Copy names from this document's tables rather than retyping them from memory, especially across sprites."),
  bullet("A \"forever ... wait (0.02) seconds ... end\" loop's real-world timing drifts slightly from the exact math (0.02 seconds is a minimum wait, not an exact one - Scratch may take slightly longer per iteration depending on what else is running), so a countdown like [wave message timer] or [time until next] will fire a little later than its exact number of seconds would suggest. This project's wording (\"after about a second\", \"every 8-15 seconds\") already assumes this looseness - don't chase exact-to-the-millisecond timing here the way a GameMaker Alarm or a Godot Timer can guarantee."),
  bullet("The very first \"when green flag clicked\" + \"forever\" script on the Enemy sprite's ORIGINAL copy only runs on that original - duplicating costumes or scripts by hand onto a fresh sprite instead of using the \"am I the original?\" pattern directly on the Enemy sprite itself will NOT give you an equivalent formation referee; it has to be the same sprite's own non-cloned copy, not a second sprite."),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Setup Guide - Scratch") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("Scratch_Setup_Guide.docx", buffer);
  console.log("done");
});
