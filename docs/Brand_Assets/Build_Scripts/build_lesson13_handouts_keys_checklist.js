const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, LevelFormat, ExternalHyperlink,
  HeadingLevel, BorderStyle, WidthType, ShadingType, PageNumber, VerticalAlign, ImageRun
} = require("docx");
const brand = require("./brand.js");

const CONTENT_WIDTH = 9360;
const border = { style: BorderStyle.SINGLE, size: 2, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };

function link(text, url) { return new ExternalHyperlink({ children: [new TextRun({ text, style: "Hyperlink" })], link: url }); }
function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] }); }
function h2(text) { return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] }); }
function h3(text) { return new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(text)] }); }
function p(text, opts = {}) { return new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text, ...opts })] }); }
function bullet(text, level = 0) { return new Paragraph({ numbering: { reference: "bullets", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }
function numbered(text, level = 0) { return new Paragraph({ numbering: { reference: "numbers", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }
function checkbox(text) { return new Paragraph({ numbering: { reference: "checks", level: 0 }, spacing: { after: 80 }, children: [new TextRun(text)] }); }
function labelBullet(label, text) {
  return new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { after: 60 },
    children: [new TextRun({ text: label + ": ", bold: true }), new TextRun(text)] });
}
function code(lines, legend) {
  // Lines starting with "@@ " are NEW this week and get a yellow highlight (marker stripped).
  const children = [];
  if (lines.some(l => l.startsWith("@@ "))) {
    children.push(new TextRun({ text: legend || "Highlighted lines are new this week; everything else is code you already have.", italics: true, size: 18, color: "555555" }));
    children.push(new TextRun({ text: "", break: 1 }));
  }
  lines.forEach((line, i) => {
    const isNew = line.startsWith("@@ ");
    const opts = { text: isNew ? line.slice(3) : line, font: "Consolas", size: 20 };
    if (isNew) opts.shading = { type: ShadingType.CLEAR, fill: "FFE98A" };
    children.push(new TextRun(opts));
    if (i < lines.length - 1) children.push(new TextRun({ text: "", break: 1 }));
  });
  return new Paragraph({
    spacing: { after: 160, before: 80 }, indent: { left: 360 },
    shading: { fill: "F0F0F0", type: ShadingType.CLEAR },
    children
  });
}
function warnBox(text) {
  return new Paragraph({
    spacing: { after: 200, before: 120 }, indent: { left: 180 },
    border: { left: { style: BorderStyle.SINGLE, size: 24, color: brand.GOLD || "A97E1F", space: 8 } },
    shading: { fill: "FBEFD9", type: ShadingType.CLEAR },
    children: [new TextRun({ text: "⚠ " + text, size: 20 })],
  });
}
function diagram(file, widthIn, heightIn, caption) {
  const data = fs.readFileSync(file);
  const kids = [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120, after: caption ? 40 : 160 },
    children: [new ImageRun({ data, transformation: { width: widthIn * 96, height: heightIn * 96 }, type: "png" })] })];
  if (caption) kids.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 160 }, children: [new TextRun({ text: caption, italics: true, size: 16, color: "888888" })] }));
  return kids;
}
const ACTIVITY = ["diagram_activity_hit_reaction.png", 5.4, 4.46, "Everything in the top box happens the instant the hit is detected. Only the enemy's own removal - the very last step - waits for the pause to finish."];
const ENGINE_DIAGRAMS = {
  GameMaker: { file: "diagram_gml_visual_l13_level1.png", w: 4.6, h: 6.22, caption: "obj_bullet's Collision event and obj_enemy's new Alarm 0 event - the block-for-block equivalent of the Level 1 code." },
};
function headerCell(text, width) {
  return new TableCell({ borders, width: { size: width, type: WidthType.DXA },
    shading: { fill: brand.NAVY2, type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 120, right: 120 },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ children: [new TextRun({ text, bold: true, color: "FFFFFF", size: 18 })] })] });
}
function bodyCell(children, width, opts = {}) {
  return new TableCell({ borders, width: { size: width, type: WidthType.DXA },
    shading: { fill: opts.fill || "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 60, bottom: 60, left: 100, right: 100 },
    verticalAlign: VerticalAlign.TOP,
    children: Array.isArray(children) ? children : [new Paragraph({ children: [new TextRun({ text: children, size: 18 })] })] });
}

const numberingConfig = {
  config: [
    { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
    { reference: "numbers", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
    { reference: "checks", levels: [{ level: 0, format: LevelFormat.BULLET, text: "☐", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
  ]
};

const stylesBlock = {
  default: { document: { run: { font: "Arial", size: 22 } } },
  paragraphStyles: [
    { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
      run: { size: 30, bold: true, font: "Arial", color: brand.NAVY },
      paragraph: { spacing: { before: 300, after: 160 }, outlineLevel: 0 } },
    { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
      run: { size: 24, bold: true, font: "Arial", color: brand.NAVY2 },
      paragraph: { spacing: { before: 220, after: 120 }, outlineLevel: 1 } },
    { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
      run: { size: 22, bold: true, font: "Arial", color: "444444" },
      paragraph: { spacing: { before: 140, after: 80 }, outlineLevel: 2 } },
  ]
};

function pageHeader(text) {
  return new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text, size: 16, color: "888888" })] })] });
}
function pageFooter() {
  return new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Page ", size: 16 }), new TextRun({ children: [PageNumber.CURRENT], size: 16 })] })] });
}

const jobs = [];

// =========================================================================
// PREP CHECKLIST
// =========================================================================
{
  const doc = new Document({
    numbering: numberingConfig,
    styles: stylesBlock,
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      headers: { default: brand.pageHeader("Lesson 13 Prep Checklist") },
      footers: { default: brand.pageFooter() },
      children: [
        brand.crestParagraph(1.3, { after: 160 }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "Lesson 13 Teacher's Checklist / Prep Guide", bold: true, size: 32, color: brand.NAVY })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "Complete before class", size: 22, color: brand.NAVY2 })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 }, children: [new TextRun({ text: "VIDEO GAME CREATION", size: 16, bold: true, color: brand.GOLD_TEXT, characterSpacing: 20 })] }),

        h2("This Week: A Hit Gets a Reaction"),
        p("Since Lesson 4, an enemy hit by a bullet has vanished instantly - functional, but not satisfying. This week adds two visual touches: a brief hit flash on the enemy right before it's removed, and an independent explosion effect that appears at that spot and plays itself out. This is the first Visual Art / animation-focused lesson of the course."),
        p("This lesson genuinely restructures each engine's hit-handling code, more than most weeks - read the Handout for your demo engine (Godot) closely before class, and skim the others so you can recognize each engine's shape of the same idea when circulating."),
        checkbox("Read the Teacher's Script's timing-mechanism comparison before class - three different engine families solve 'pause before finishing the kill' three different ways this week, and it's worth understanding all three before fielding student questions."),

        h2("Self-Contained Lesson Assets"),
        p("Two new placeholder assets are provided in this lesson's Assets folder: explosion_placeholder.png (a simple burst/star shape) and enemy_invader_white.png (the same silhouette as Lesson 4's enemy_invader_red.png, recolored solid white - this is the flash sprite for Godot, Unity, GameMaker, and Unreal, swapped in briefly on hit instead of tinted, for the same reason this course's sprite-swap Recolor from Lesson 2 exists: a multiply-based color tint can only darken/mix with a sprite's existing color, so tinting an already-colored enemy toward white produces no visible change at all - swapping to a genuinely white sprite is the only way to get an actual white flash). Unreal's own BP_Enemy Material hits this exact trap too, since Lesson 4 built its Color parameter as a multiply against the enemy's real texture (the same technique Godot's modulate and Unity's SpriteRenderer.color use) - Set Vector Parameter Value(\"Color\", White) would be just as invisible there as it is in Godot or Unity, which is why Unreal's own flash swaps in M_Enemy_White (built from this sprite) with a Set Material node instead. TIC-80 students draw their own white flash sprite directly in the Sprite Editor, and Scratch uses its own color-cycling Graphic Effect (not a multiply tint, so it isn't affected either); GDevelop's Level 1 uses the Flash extension's blink action, which just toggles visibility and works regardless of sprite color. 001 Game Creator's built-in Actor - Flash action is a genuine engine feature, not a manual tint, so it's unaffected too."),
        checkbox("Confirm explosion_placeholder.png and enemy_invader_white.png are both present and import cleanly on the demo laptop before class."),
        checkbox("Godot / Unity / GameMaker specifically: confirm the enemy visibly turns white (not just brighter or unchanged) for the flash - if it doesn't, the flash sprite likely wasn't imported/assigned, and the code silently fell back to a no-op tint."),

        h2("Continuity From Lesson 12"),
        checkbox("Remind students to open their own [YourName]Game project from Lesson 12, not create a new one."),
        checkbox("If a student's Lesson 12 project is lost or broken, have a pre-built \"Lesson 12 complete\" starter available per engine (from the Lesson 12 Teacher's Keys) so they aren't blocked."),

        h2("Engine Verification"),
        checkbox("Confirm the demo laptop's Lesson 11-12 exercises (multiple waves, all four sounds) still work for all 8 engines."),
        checkbox("Test a full round on every engine before class: a hit should flash the enemy briefly, an explosion should appear and clean itself up, and score/lives/wave/win-lose logic should all still behave exactly as before - none of today's changes should alter WHEN score or the win-check actually resolve, only how the enemy's removal looks."),
        checkbox("GameMaker and TIC-80 specifically: confirm the enemy's actual destruction now happens slightly after the hit is registered (via an Alarm or countdown), not in the same instant - this is intentional this week, not a regression."),
        checkbox("001 Game Creator (Windows demo laptop): confirm the Actor – Flash action is available in your installed version and produces a visible flash; if the enemy is destroyed before the flash completes, that's a known, acceptable limitation this week (see the Handout's troubleshooting note) - the explosion effect is this engine's primary required visual."),

        h2("Materials"),
        checkbox("Print or queue digital copies of all 8 Student Handouts (or confirm students can access their engine's version electronically)."),
        checkbox("Have the 8 Teacher's Keys on hand (instructor reference only - do not distribute) in case a student needs a worked example beyond Level 1."),
        checkbox("Bring: demo laptop, projector cable/adapter, handout copies."),

        h2("Known Gotchas This Week"),
        bullet("The most likely mistake: delaying or moving the score/win-check logic itself, rather than only delaying the enemy's final visual removal - the two must stay separate. Watch for this specifically since it's an easy line to blur."),
        bullet("A close second: forgetting to reset a flashed sprite/texture back to normal (relevant mainly for any engine where an object could theoretically be reused, e.g. an object pool) - low risk this week since every enemy that flashes is destroyed a fraction of a second later, but worth a mention if a student asks."),
        bullet("This is a genuinely fun week for students - encourage them to actually watch their explosions rather than just confirming they exist, and to compare notes with classmates on other engines during the share-out."),
        bullet("If a cluster finishes Level 1 quickly, point them at Level 3's animation-timing ideas rather than rushing ahead to Lesson 14's material."),
      ]
    }]
  });
  jobs.push([doc, "Lesson_13_Prep_Checklist.docx"]);
}

// =========================================================================
// STUDENT HANDOUTS
// =========================================================================
function buildHandout(data) {
  const children = [
    brand.crestParagraph(1.2, { after: 140 }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "Lesson 13: A Hit That Reacts", bold: true, size: 30, color: brand.NAVY })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: data.engine, size: 24, color: brand.NAVY2 })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 }, children: [new TextRun({ text: "VIDEO GAME CREATION", size: 16, bold: true, color: brand.GOLD_TEXT, characterSpacing: 20 })] }),
    p("This week: getting hit finally LOOKS like getting hit. A brief flash, then a small explosion, before the enemy disappears.", { bold: true }),
    p("Open your own [YourName]Game project from Lesson 12 - don't start a new one.", { bold: true }),
    p("Important: your score, lives, wave, and win/lose logic should all still work exactly as before. Today only changes how the enemy's removal LOOKS, not when your game-state actually changes.", { italics: true, color: "555555" }),
    h2("Setup"),
    ...data.setup.map(s => numbered(s)),
    h2("Level 1 - Minimal (MVP)"),
    p("On every hit, the enemy briefly flashes, and a small independent explosion effect appears and cleans itself up. Score, lives, wave, and win/lose logic are all unaffected.", { italics: true }),
    ...diagram(...ACTIVITY),
    ...data.level1.map(s => numbered(s)),
  ];
  if (data.level1Code) children.push(code(data.level1Code));
  if (data.altPath) {
    children.push(h2("Alternate Path: " + data.altPath.title));
    children.push(p(data.altPath.intro, { italics: true, color: "555555" }));
    children.push(...data.altPath.steps.map(s => numbered(s)));
    if (data.altPath.code) children.push(code(data.altPath.code));
    if (data.altPath.note) children.push(p(data.altPath.note, { italics: true, color: "555555" }));
    if (data.file === "GameMaker") children.push(...diagram(ENGINE_DIAGRAMS.GameMaker.file, ENGINE_DIAGRAMS.GameMaker.w, ENGINE_DIAGRAMS.GameMaker.h, ENGINE_DIAGRAMS.GameMaker.caption));
  }
  children.push(
    h2("Level 2 - Complete (Alpha/Beta)"),
    p("The flash and explosion play correctly on every single hit, with no leftover explosions, no enemies stuck mid-flash, and no change to score/lives/wave timing.", { italics: true }),
    ...data.level2.map(s => bullet(s)),
    h2("Level 3 - Refined (Ready to Publish) - pick any that interest you"),
    ...data.level3.map(s => bullet(s)),
    h2("If Something's Wrong"),
    ...data.trouble.map(s => bullet(s)),
    h2("Want More?"),
    p(data.resource),
  );

  return new Document({
    numbering: numberingConfig,
    styles: stylesBlock,
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      headers: { default: brand.pageHeader("Lesson 13 Handout - " + data.engine) },
      footers: { default: brand.pageFooter() },
      children,
    }]
  });
}

const handoutData = [
  {
    engine: "Scratch", file: "Scratch",
    setup: [
      "Open your [YourName]Game project from Lesson 12.",
      "Add the explosion_placeholder.png costume to a brand-new sprite named Explosion (Scratch will let you draw/import a new sprite from a file).",
      "Import enemy_invader_white.png (this lesson's Assets folder) as a NEW COSTUME on the Enemy sprite itself - not a new sprite. In the Costumes tab, use the upload/import costume option so it becomes a second costume alongside the Enemy's existing red one. Rename the two costumes clearly - e.g. normal and flash - so the switch-costume blocks below are unambiguous.",
      "Create two new variables, for all sprites: hit_x and hit_y. Scratch's broadcast doesn't carry any data along with it, and \"go to [Enemy]\" would go to the Enemy sprite's own template position, not the specific clone that actually got hit - these two variables are how the Explosion sprite finds out WHERE to appear.",
      "Add \"switch costume to [normal]\" to the Enemy's existing \"when I receive [spawn enemies]\" spawn script (or wherever each enemy resets), so a fresh enemy never starts already showing its flash costume.",
    ],
    level1: [
      "On the Explosion sprite, add a separate script: \"when green flag clicked\" -> hide. This guarantees Explosion starts hidden every time you play, regardless of whatever visibility state got left over from editing - more reliable than just toggling the eye icon in the Sprite pane, since that's easy to forget or to accidentally flip back on later.",
      "On the same sprite, add a second new script: \"when I receive [explosion]\" -> show -> go to x: (hit_x) y: (hit_y) -> wait 0.2 seconds -> hide. hit_x/hit_y (set by the Enemy clone right before broadcasting) are what make this work correctly even with multiple Enemy clones on screen - \"go to [Enemy v]\" would always go to the Enemy template sprite's own position, never whichever clone actually got hit.",
      "In the Enemy's touching-Bullet branch, right after the existing \"start sound [sfx_hit]\" line, add: \"set [hit_x] to (x position)\" and \"set [hit_y] to (y position)\" (captures THIS clone's own position, using Scratch's built-in x position/y position reporters), then \"broadcast [explosion]\" (spawns the visual independently, with zero effect on anything else) and \"switch costume to [flash]\" - all four run immediately, same as the sound.",
      "Switching to the flash costume is a genuine costume swap, not a color effect - \"set [color] effect\" in Scratch shifts HUE around the color wheel rather than blending toward white, so it never actually produces a white flash on a colored sprite. Swapping to the enemy_invader_white.png costume imported in Setup is the only way to get a genuinely white flash here.",
      "Your existing \"broadcast [enemy hit]\" stays exactly where it already is, right after those new lines - GameManager still hears about the hit, and still updates score/enemies_remaining/wave-check, at exactly the same instant as last week. Nothing about that broadcast changes.",
      "Add \"wait 0.1 seconds\" AFTER broadcast [enemy hit], then move \"delete this clone\" to run after that wait - this is the only thing actually delayed: the enemy sticks around, visibly flashed, for a moment before it's actually removed. No need to switch back to the normal costume first - the clone is deleted a moment later anyway.",
      "Click the stage and play through a full round - each hit should flash the enemy white briefly, and a small burst should appear at that spot for a moment.",
    ],
    level1Code: [
      "Enemy's touching-Bullet branch (revised):",
      "if <touching Bullet?> then",
      "  start sound [sfx_hit]",
      "@@   set [hit_x] to (x position)",
      "@@   set [hit_y] to (y position)",
      "@@   broadcast [explosion]",
      "@@   switch costume to [flash]",
      "  broadcast [enemy hit]",
      "@@   wait 0.1 seconds",
      "  delete this clone",
      "",
      "@@ Explosion sprite's own scripts (NEW - two separate scripts):",
      "@@ when green flag clicked",
      "@@ hide",
      "",
      "@@ when I receive [explosion]",
      "@@ show",
      "@@ go to x: (hit_x) y: (hit_y)",
      "@@ wait 0.2 seconds",
      "@@ hide",
    ],
    level2: [
      "Play a full round: every single hit shows a flash and an explosion, with no enemy getting visually \"stuck\" flashed.",
      "Confirm score, wave-clear, and win/lose all still happen at exactly the moments they did last week - broadcast [enemy hit] hasn't moved at all, only delete this clone is delayed.",
      "Confirm the broadcast-based Explosion sprite never blocks or delays anything else - broadcasts don't wait for their receivers to finish.",
      "Shoot two enemies in different spots in quick succession and confirm each explosion appears at the RIGHT enemy's position, not both appearing at the same spot - this is exactly what hit_x/hit_y are for.",
    ],
    level3: [
      "Visual: instead of one flat 0.1-second flash, alternate between the flash and normal costumes a couple of times (e.g. flash, normal, flash) with short waits between - try around 0.1 seconds each, fast enough to read as a flicker but slow enough to actually be visible. Since Enemy only has these two costumes (normal and flash, in that order from Setup), you can swap the single \"switch costume to [flash]\" for three \"next costume\" blocks with a wait after each of the first two - each clone always starts on normal, so next costume just toggles it back and forth: flash, (wait), normal, (wait), flash, then straight into broadcast [enemy hit]. This only works as a clean toggle because there are exactly two costumes in that order - if Enemy ever gains a third costume later, go back to explicit \"switch costume to [name]\" blocks instead.",
      "Visual: grow the Explosion as it plays - \"set size to (100) %\" right when it appears (so leftover size from a previous explosion doesn't carry over, since this is the same Explosion sprite reused every time, not a fresh clone), then step up to 105%, 110%, 115% with the same short waits you'd use for a flicker, for a simple expanding-burst look - the same idea as the explosion-scaling stretch goal in every other engine this week. (If you'd rather hand-animate instead: give the Explosion sprite 2-3 different costumes and cycle through them with \"next costume\" during its 0.2-second lifetime - duplicate the costume in the Costumes tab and edit each copy in the Paint Editor - but the size-based approach needs no extra art at all.)",
      "Structure: notice the Explosion sprite knows nothing about score, lives, or waves - it does exactly one job, triggered independently of the rest of the hit-handling logic.",
    ],
    trouble: [
      "Enemy vanishes instantly, no flash visible: confirm \"wait 0.1 seconds\" was actually added, and that \"delete this clone\" was moved to AFTER it, not before.",
      "Enemy flashes some other color instead of white, or doesn't visibly change at all: confirm the flash uses \"switch costume to [flash]\", not \"set [color] effect to 100\" - the color effect shifts hue rather than blending toward white, so it was never capable of producing a true white flash here.",
      "Explosion never appears, or always appears in the same wrong spot: confirm hit_x/hit_y are being set (from the Enemy clone's own x position/y position) immediately BEFORE broadcast [explosion], and that Explosion's own script uses \"go to x: (hit_x) y: (hit_y)\", not \"go to [Enemy v]\" - the latter always goes to the Enemy template sprite's own position, never the specific clone that was actually hit.",
      "Score changes twice per hit, or win-check fires early: confirm \"broadcast [enemy hit]\" wasn't accidentally duplicated or moved when adding the new lines - it should still appear exactly once, in its original spot.",
    ],
    resource: "Student Resource List > Scratch section, or scratch.mit.edu/ideas",
  },
  {
    engine: "Godot Engine", file: "Godot",
    setup: [
      "Open your [YourName]Game project from Lesson 12.",
      "Create a new scene with a Sprite2D as its ROOT node (not a Node2D/other wrapper with a Sprite2D nested underneath it - the Sprite2D itself must be the root). Name it Explosion, set its Texture to explosion_placeholder.png.",
      "Add a Timer node as a DIRECT CHILD of that Sprite2D root. In the Inspector, set Wait Time = 0.2, turn One Shot on, AND turn Autostart on - without Autostart, the Timer never begins counting down on its own, and the explosion will sit on screen forever.",
      "Attach a brand-new script to the Sprite2D root node - this is a separate script from enemy.gd; the explosion manages its own cleanup with zero help from the Enemy or main scene. In its _ready(), connect the Timer's timeout signal to a function that calls queue_free() (code below). Save the scene as explosion.tscn.",
      "Import enemy_invader_white.png (this lesson's Assets folder) into your project - it's the same enemy silhouette as Lesson 4's sprite, pre-recolored solid white, used below for the hit flash.",
    ],
    level1: [
      "On the Enemy scene's script, find _on_hitbox_area_entered() - by now (since Lesson 12 made Lesson 4's Level 3 sound mandatory) it already destroys the bullet, disables the Enemy's own Hitbox, plays the hit sound, hides the Enemy immediately, and awaits the sound's own finished signal before queue_free(). This lesson removes hide() entirely: the Enemy needs to stay VISIBLE now, so the new flash can actually be seen.",
      "Right after disabling the Hitbox and playing the hit sound, instantiate explosion.tscn at global_position and add it to the scene (code below) - this happens immediately and independently, right alongside the existing sound, with zero effect on anything else. The explosion scene's own script (from Setup) is what makes it clean itself up a moment later - enemy.gd only ever spawns it and never touches it again.",
      "Swap the Enemy's texture to enemy_invader_white.png for the flash, then keep the existing destroyed.emit() call running immediately after that, unchanged - score/wave/win-check must happen at exactly the same instant as last week. Only THEN await get_tree().create_timer(0.1).timeout to pause this function for a tenth of a second, with queue_free() moved to after the await. A color tint (modulate) won't work here: modulate multiplies the sprite's existing color, and multiplying any color by white leaves it completely unchanged - a genuinely white sprite is the only way to get a visible white flash on colored source art, the same reason Lesson 2's Recolor swaps sprites instead of tinting them.",
      "The old await $Hit.finished is replaced by this new await get_tree().create_timer(0.1).timeout - queue_free() still waits for something before it runs, it's just waiting on the flash timer now instead of the sound. $Hit.play() still runs immediately, so the hit sound still plays; just keep sfx_hit.wav short (around a tenth of a second or less), since a longer custom hit sound is no longer explicitly waited on and could get cut off.",
      "Run the scene and play through a full round - each hit should flash the enemy white briefly, and a small burst should appear at that spot for a moment.",
    ],
    level1Code: [
      "# Enemy's hit-detection function (revised):",
      "@@ const FLASH_TEXTURE = preload(\"res://enemy_invader_white.png\")",
      "",
      "func _on_hitbox_area_entered(area):",
      "    area.get_parent().queue_free()",
      "    $Hitbox.set_deferred(\"monitoring\", false)",
      "    $Hit.play()",
      "@@     var explosion = explosion_scene.instantiate()",
      "@@     explosion.global_position = global_position",
      "@@     get_tree().current_scene.add_child(explosion)",
      "@@     texture = FLASH_TEXTURE",
      "    destroyed.emit()",
      "@@     await get_tree().create_timer(0.1).timeout",
      "    queue_free()",
      "",
      "@@ # explosion.tscn's own script, attached to its Sprite2D root (NEW):",
      "@@ extends Sprite2D",
      "",
      "@@ func _ready():",
      "@@     $Timer.timeout.connect(_on_timer_timeout)",
      "",
      "@@ func _on_timer_timeout():",
      "@@     queue_free()",
    ],
    level2: [
      "Play a full round: every single hit shows a flash and an explosion, with no enemy left stuck mid-flash.",
      "Confirm score, wave-clear, and win/lose all still happen at exactly the moments they did last week - destroyed.emit() runs before the await, so GameManager hears about the hit immediately; only queue_free() is delayed.",
      "Confirm explosion.tscn instances never pile up - each one removes itself via its own Timer, with no help from the Enemy.",
      "Confirm the hit sound still plays audibly on every hit - $Hit.play() is unchanged and still unawaited, it just isn't explicitly protected from being cut short anymore the way await $Hit.finished used to protect it.",
    ],
    level3: [
      "Visual: instead of one flat instant swap, alternate texture between FLASH_TEXTURE and the Enemy's normal texture 2-3 times across the 0.1 seconds (with tiny awaits between) for a flicker instead of a single snap.",
      "Visual: scale the explosion up slightly over its 0.2-second lifetime using a Tween, so it feels like it's expanding rather than just appearing and vanishing.",
      "Structure: notice explosion.tscn knows nothing about score, lives, or waves - it's a fully self-contained scene, the same discipline as this course's bullets and enemies.",
    ],
    trouble: [
      "Enemy vanishes instantly, no flash visible: confirm await get_tree().create_timer(0.1).timeout was actually added, and that queue_free() comes AFTER it (destroyed.emit() should stay BEFORE the await, not move with it).",
      "Enemy disappears but never visibly turns white: confirm enemy_invader_white.png was actually imported and FLASH_TEXTURE's preload path matches where it landed in the project - a missing/misnamed path fails silently and the sprite just keeps its normal texture.",
      "Explosion never appears, or an error about a missing scene: confirm explosion_scene is preloaded/exported and assigned to the actual explosion.tscn file.",
      "Explosions appear but never disappear, piling up on screen: two separate things can cause this, and it's worth checking both. First, confirm the Timer's Autostart is actually turned ON in the Inspector - Wait Time and One Shot alone don't start the countdown, and a Timer that never starts never fires timeout. Second, confirm explosion.tscn's own root node (the Sprite2D) actually has its own script attached, with a _ready() that connects $Timer.timeout to a function calling queue_free() - this is a NEW, separate script from enemy.gd; enemy.gd only ever spawns the explosion and has no way to reach into it and clean it up later. Also double-check the Timer is a DIRECT CHILD of the script's own node (not nested under some other wrapper node) - $Timer only finds a direct child, not a grandchild.",
      "Two hits on the same enemy cause an error: confirm area.get_parent().queue_free() (the bullet) and $Hitbox.set_deferred(\"monitoring\", false) both happen immediately, before the await, so a second overlapping bullet can't re-trigger this same function on an enemy already mid-flash.",
      "Enemy never actually disappears, even though it flashes correctly: this almost always means area.queue_free() was called instead of area.get_parent().queue_free() somewhere - area IS the bullet's own Hitbox child node, not the Bullet scene's root, so destroying only the Hitbox leaves the actual Bullet (sprite, movement, everything) still alive on screen, just no longer able to detect collisions.",
    ],
    resource: "Student Resource List > Godot section, or docs.godotengine.org",
  },
  {
    engine: "Unity", file: "Unity",
    setup: [
      "Open your [YourName]Game project from Lesson 12.",
      "Create a small Explosion prefab: a GameObject with a SpriteRenderer (Sprite = explosion_placeholder.png) and a script that calls Destroy(gameObject, 0.3f) in Start() - it cleans itself up automatically, no help needed from anything else.",
      "Import enemy_invader_white.png (this lesson's Assets folder) into your project - it's the same enemy silhouette as Lesson 4's sprite, pre-recolored solid white, used below for the hit flash.",
    ],
    level1: [
      "Hit detection stays exactly where it's always been since Lesson 4 - on Bullet.cs's own OnTriggerEnter2D, checking other.CompareTag(\"Enemy\"). Nothing about WHERE the hit is detected changes this week.",
      "In Enemy.cs, add public GameObject explosionPrefab, public SpriteRenderer spriteRenderer, and public Sprite flashSprite fields, and assign them in the Inspector (flashSprite = enemy_invader_white.png). Add using System.Collections; to Enemy.cs's using block if it isn't already there - Coroutines need it.",
      "In Enemy.cs, add a new Coroutine - public IEnumerator HandleHit() (code below) - Unity's first Coroutine this course, so the Enemy can pause its OWN removal partway through without freezing the rest of the game. Inside it: Instantiate the explosion immediately, swap spriteRenderer.sprite to flashSprite, then yield return new WaitForSeconds(0.1f), then Destroy(gameObject) - that's the only line actually delayed. A color tint (spriteRenderer.color) won't work here: it multiplies the sprite's existing color, and multiplying any color by white leaves it completely unchanged - a genuinely white sprite is the only way to get a visible white flash on colored source art, the same reason Lesson 2's Recolor swaps sprites instead of tinting them.",
      "Back in Bullet.cs's OnTriggerEnter2D: keep hitSound and GameManager.RegisterKill() running immediately and unchanged - score/sound/wave/win-check must still happen at exactly the same instant as last week. Right after those, instead of calling Destroy(other.gameObject) directly, grab the Enemy component and start ITS Coroutine instead: Enemy enemy = other.GetComponent<Enemy>(); enemy.StartCoroutine(enemy.HandleHit());. A Coroutine always runs on whichever MonoBehaviour you call StartCoroutine() from - starting it on enemy, not on Bullet itself, is what lets the Enemy keep pausing and flashing even after the Bullet that hit it is already gone.",
      "Add one more line right before that: other.enabled = false; (disabling the Collider2D that was passed in). The Enemy no longer disappears the instant it's hit - it stays on screen, flashing, for 0.1 seconds - so without this, a second overlapping bullet could trigger OnTriggerEnter2D against the very same, already-hit enemy and double-register a kill.",
      "Bullet.cs still destroys itself (Destroy(gameObject)) immediately, exactly as it always has - only the Enemy's own removal is delayed now, and it's the Enemy's own Coroutine doing the delaying, not Bullet's.",
      "Also notice the hit sound now plays via AudioSource.PlayClipAtPoint(hitSound, Camera.main.transform.position) - at the camera, not the enemy's own position - matching the same pattern your other round-ending sounds already use, not Lesson 4's original (and, as of this lesson, corrected) transform.position placement.",
      "Press Play and play through a full round - each hit should flash the enemy white briefly, and a small burst should appear at that spot for a moment.",
    ],
    level1Code: [
      "// Bullet.cs's OnTriggerEnter2D (revised):",
      "void OnTriggerEnter2D(Collider2D other) {",
      "    if (other.CompareTag(\"Enemy\")) {",
      "@@         other.enabled = false;",
      "@@         Enemy enemy = other.GetComponent<Enemy>();",
      "@@         AudioSource.PlayClipAtPoint(hitSound, Camera.main.transform.position);",
      "        GameManager.RegisterKill();",
      "@@         enemy.StartCoroutine(enemy.HandleHit());",
      "        Destroy(gameObject);",
      "    }",
      "}",
      "",
      "// Enemy.cs (new fields and Coroutine):",
      "@@ public GameObject explosionPrefab;",
      "@@ public SpriteRenderer spriteRenderer;",
      "@@ public Sprite flashSprite;",
      "",
      "@@ public IEnumerator HandleHit() {",
      "@@     Instantiate(explosionPrefab, transform.position, Quaternion.identity);",
      "@@     spriteRenderer.sprite = flashSprite;",
      "@@     yield return new WaitForSeconds(0.1f);",
      "@@     Destroy(gameObject);",
      "@@ }",
    ],
    level2: [
      "Play a full round: every single hit shows a flash and an explosion, with no enemy left stuck mid-flash.",
      "Confirm score, wave-clear, and win/lose all still happen at exactly the moments they did last week - yield only pauses the Enemy's OWN Coroutine, nothing else in the game pauses.",
      "Confirm explosion prefabs never pile up in the Hierarchy - each one destroys itself via Destroy(gameObject, 0.3f), with no help from the Enemy.",
      "Shoot two bullets at the same enemy in quick succession and confirm score only goes up once - other.enabled = false disabling the Collider2D the instant it's hit is what prevents the second bullet from also registering a kill.",
    ],
    level3: [
      "Visual: instead of one flat instant swap, alternate spriteRenderer.sprite between flashSprite and the enemy's normal sprite 2-3 times across the 0.1 seconds (with tiny waits between) for a flicker instead of a single snap.",
      "Visual: scale the explosion prefab up slightly over its lifetime with a small script using Time.deltaTime, so it feels like it's expanding.",
      "Structure: notice the explosion prefab knows nothing about score, lives, or waves - it's a fully self-contained object, the same discipline as this course's bullets and enemies.",
    ],
    trouble: [
      "Enemy vanishes instantly, no flash visible: confirm Bullet.cs is actually calling enemy.StartCoroutine(enemy.HandleHit()) rather than destroying the enemy directly, and that HandleHit() itself is a real Coroutine (IEnumerator, not void).",
      "Enemy disappears but never visibly turns white: confirm flashSprite is actually assigned in the Inspector to enemy_invader_white.png, not left empty or still pointing at the normal sprite.",
      "Explosion never appears: confirm explosionPrefab is actually assigned in the Inspector, not left empty.",
      "Score increases by 20 instead of 10 on some hits: confirm other.enabled = false runs before enemy.StartCoroutine(...) in Bullet.cs's OnTriggerEnter2D, not after - a second overlapping bullet can otherwise trigger the same still-alive, still-flashing enemy a second time.",
      "Hit sound is missing or barely audible: confirm hitSound is actually assigned in the Inspector, and that the call uses Camera.main.transform.position, not transform.position - PlayClipAtPoint() always creates a 3D audio source with real distance rolloff, so a sound played at the enemy's own position (far from the camera/listener) can end up almost inaudible even though it's technically playing.",
    ],
    resource: "Student Resource List > Unity section, or learn.unity.com",
    altPath: {
      title: "Visual Scripting",
      intro: "The same flash-then-explode idea works in a Script Graph, using a Wait For Seconds node in place of a C# Coroutine - split across Bullet's graph (which still detects the hit) and a new graph on Enemy (which handles its own delayed removal).",
      steps: [
        "On Bullet's existing hit-detection graph, right after the existing RegisterKill and sound nodes (unchanged), add a Set Variable node (Enabled = false) targeting the Enemy's Collider2D, then a node that triggers a Custom Event named HandleHit on the Enemy object specifically - not on Bullet's own graph.",
        "On the Enemy's own graph, add a Custom Event node named HandleHit that chains: Instantiate (explosion prefab) -> Set Sprite (flashSprite, not Color, which would multiply against the enemy's existing color and produce no visible change) -> Wait For Seconds (0.1) -> Destroy (self). Triggering this event on the Enemy, rather than running the wait on Bullet's own graph, is what lets the Enemy keep flashing after Bullet is already gone.",
      ],
    },
  },
  {
    engine: "GameMaker", file: "GameMaker",
    setup: [
      "Open your [YourName]Game project from Lesson 12.",
      "Create a new object, obj_explosion, with a Sprite (import explosion_placeholder.png). In its Create event, set alarm[0] = 12. In its new Alarm 0 event, call instance_destroy() - it cleans itself up automatically.",
      "Import enemy_invader_white.png (this lesson's Assets folder) as a new sprite, spr_enemy_flash - it's the same enemy silhouette as obj_enemy's existing sprite, pre-recolored solid white, used below for the hit flash.",
    ],
    level1: [
      "GameMaker code can't pause mid-event, so this week's delay works differently: obj_bullet's Collision event starts the flash and sets an alarm on the enemy; a NEW Alarm 0 event on obj_enemy actually finishes removing it.",
      "On obj_bullet's Collision event with obj_enemy, right after the existing sound/score/win-check lines, add: instance_create_layer(other.x, other.y, \"Instances\", obj_explosion) (spawns the explosion immediately, independent of everything else), other.sprite_index = spr_enemy_flash (swaps to the flash sprite - image_blend won't work here, since it multiplies the sprite's existing color and multiplying any color by white leaves it completely unchanged, the same reason Lesson 2's Recolor swaps sprites instead of tinting them), and other.alarm[0] = 6.",
      "Remove instance_destroy(other) from obj_bullet's Collision event - the enemy is no longer destroyed here.",
      "Add a new Alarm 0 event to obj_enemy containing exactly one line: instance_destroy() - this is where the enemy actually disappears now, a fraction of a second after being hit.",
      "Press F5 (Run) and play through a full round - each hit should flash the enemy briefly, and a small burst should appear at that spot for a moment.",
    ],
    level1Code: [
      "// obj_bullet Collision event with obj_enemy (revised):",
      "audio_play_sound(sfx_hit, 1, false);",
      "@@ instance_create_layer(other.x, other.y, \"Instances\", obj_explosion);",
      "@@ other.sprite_index = spr_enemy_flash;",
      "@@ other.alarm[0] = 6;",
      "obj_gamemanager.enemies_remaining -= 1;",
      "obj_gamemanager.__dnd_score += 10;",
      "if (obj_gamemanager.enemies_remaining <= 0) {",
      "    if (obj_gamemanager.wave >= obj_gamemanager.total_waves) {",
      "        obj_gamemanager.has_won = true;",
      "        obj_gamemanager.game_active = false;",
      "        audio_play_sound(sfx_win, 1, false);",
      "    } else {",
      "        obj_gamemanager.wave += 1;",
      "        obj_gamemanager.enemies_remaining = 5;",
      "        audio_play_sound(sfx_wave, 1, false);",
      "        spawn_enemies();",
      "    }",
      "}",
      "instance_destroy(self);",
      "",
      "// obj_enemy's NEW Alarm 0 event:",
      "@@ instance_destroy();",
    ],
    level2: [
      "Play a full round: every single hit shows a flash and an explosion, with no enemy left stuck mid-flash.",
      "Confirm score, wave-clear, and win/lose all still happen at exactly the moments they did last week - only obj_enemy's actual removal is 6 steps later than before.",
      "Confirm obj_explosion instances never pile up - each one destroys itself via its own Alarm 0, with no help from obj_enemy.",
    ],
    level3: [
      "Visual: instead of one flat instant swap, toggle sprite_index between spr_enemy_flash and the enemy's normal sprite every couple of steps across the 6-step alarm window, for a flicker instead of a single snap.",
      "Visual: grow obj_explosion's image_xscale/image_yscale from 0.5 to 1.5 across its Alarm 0 lifetime for an expanding-burst look.",
      "Structure: notice obj_explosion knows nothing about score, lives, or waves - it's a fully self-contained object, the same discipline as this course's bullets and enemies.",
    ],
    trouble: [
      "Enemy vanishes instantly, no flash visible: confirm instance_destroy(other) was actually removed from obj_bullet's Collision event, and that other.alarm[0] = 6 is set instead.",
      "Enemy disappears but never visibly turns white: confirm spr_enemy_flash was actually imported from enemy_invader_white.png and that other.sprite_index = spr_enemy_flash (not image_blend) is what's being set.",
      "Enemy never disappears at all: confirm obj_enemy actually has a new Alarm 0 event with instance_destroy() in it - setting an alarm does nothing without a matching Alarm event.",
      "\"You Win!\" or wave-clear timing feels off: it shouldn't - confirm score/enemies_remaining/win-check are still all inside obj_bullet's Collision event, unchanged, not accidentally moved into the new Alarm 0 event.",
    ],
    resource: "Student Resource List > GameMaker section, or manual.gamemaker.io",
    altPath: {
      title: "GML Visual (no typing)",
      intro: "The same collision-then-alarm pattern works as drag-and-drop blocks instead of typed code.",
      steps: [
        "On obj_bullet's Collision event (GML Visual), add a \"Create Instance\" block for obj_explosion, a \"Set Sprite\" block (Instance category) targeting other with Sprite = spr_enemy_flash (not a \"Set Instance Variable\" block on image_blend - a color tint can't produce a true white flash on a colored sprite), and a \"Set Alarm\" block for other.alarm[0], right alongside your existing score/sound blocks.",
        "Remove the \"Destroy Instance\" block that targeted the enemy, and add a new Alarm 0 event on obj_enemy with a single \"Destroy Instance\" block (targeting self).",
      ],
    },
  },
  {
    engine: "GDevelop", file: "GDevelop",
    setup: [
      "Open your [YourName]Game project from Lesson 12.",
      "Add a new Sprite object named Explosion, using explosion_placeholder.png as its image.",
      "In the Extensions panel, install the official \"Flash\" extension if it isn't already installed (one click) - this makes the Flash behavior available to add to objects, but doesn't attach it to anything yet.",
      "Select Enemy, open its Behaviors tab, click Add a behavior, search \"Flash,\" and Apply. Flash visibility (blink) is an action that belongs to this behavior, not a general action - it won't show up in Enemy's action list until this step is done, even though the extension itself is already installed.",
    ],
    level1: [
      "On the bullet-enemy collision event, right after the existing score/sound actions, add: Create object Explosion at Enemy.X(), Enemy.Y() (spawns immediately, independent of everything else) and Flash visibility (blink) of Enemy, Duration 0.3 seconds - the Flash behavior's blink action (now available since the behavior was added to Enemy in Setup), which toggles the Enemy's visibility on/off for that duration. This is deliberately the blink action, not the Flash behavior's separate color-tint action: a color tint multiplies against the Enemy's existing color, and multiplying any color by white leaves it completely unchanged - it wouldn't actually flash on a colored sprite like ours. Blink works regardless of sprite color, since it's just toggling visibility.",
      "Add a Wait 0.1 seconds action right after the flash action, still inside the same event.",
      "Move Delete Enemy to come AFTER the Wait action - everything else in the event (Score, EnemiesRemaining, Play a sound, Delete Bullet) stays exactly where it was, unchanged.",
      "Add a separate event: Condition: Explosion has existed for more than 0.3 seconds -> Action: Delete Explosion, so explosions clean themselves up automatically.",
      "Click Preview and play through a full round - each hit should flash the enemy briefly, and a small burst should appear at that spot for a moment.",
    ],
    level1Code: [
      "Bullet-Enemy collision event (revised):",
      "Condition: Bullet is in collision with Enemy",
      "Action: Score = Score + 10",
      "Action: EnemiesRemaining = EnemiesRemaining - 1",
      "Action: Play a sound (sfx_hit.wav)",
      "@@ Action: Create object Explosion at Enemy.X(), Enemy.Y()",
      "@@ Action: Flash visibility (blink) of Enemy, Duration 0.3",
      "Action: Delete Bullet",
      "@@ Action: Wait 0.1 seconds",
      "Action: Delete Enemy",
      "",
      "Separate event (explosion self-cleanup):",
      "@@ Condition: Explosion has existed for more than 0.3 seconds",
      "@@ Action: Delete Explosion",
    ],
    level2: [
      "Play a full round: every single hit shows a flash and an explosion, with no enemy left stuck mid-flash.",
      "Confirm score, wave-clear, and win/lose all still happen at exactly the moments they did last week - EnemiesRemaining changes immediately, only Delete Enemy is delayed.",
      "Confirm Explosion objects never pile up - each one deletes itself via its own timed event, with no help from the collision event.",
    ],
    level3: [
      "Visual: add the official Tween behavior to Explosion, and tween its scale from 0.5 to 1.5 over 0.3 seconds for an expanding-burst look instead of a static image.",
      "Visual: try the Flash extension's separate color-tint-flash action instead of the blink action, and see what happens on your Enemy's actual sprite color - a multiply-based tint can only darken/mix with a sprite's existing color, so a \"white\" tint on a colored sprite comes out looking like the original color, not white. It's still worth trying (and a reasonable stretch goal), but pick a color noticeably different from your Enemy's own for a result you can actually see, rather than white specifically.",
      "Structure: notice Explosion knows nothing about score, lives, or waves - it's a fully self-contained object, the same discipline as this course's bullets and enemies.",
    ],
    trouble: [
      "Enemy vanishes instantly, no flash visible: confirm Wait 0.1 seconds was actually added, and Delete Enemy comes AFTER it, not before.",
      "Explosion never appears: confirm the Flash extension is actually installed, and that Create object Explosion references the correct object name.",
      "Explosions pile up and never disappear: confirm the separate self-cleanup event's \"has existed for more than\" condition is actually targeting the Explosion object, not a typo'd name.",
      "Enemy doesn't flash at all, even though the extension is installed: installing the Flash extension only makes the behavior available to add - it doesn't attach it to any object automatically. Confirm the Flash behavior was actually added to Enemy specifically (Enemy > Behaviors tab).",
    ],
    resource: "Student Resource List > GDevelop section, or wiki.gdevelop.io",
  },
  {
    engine: "TIC-80", file: "TIC-80",
    setup: [
      "Open your [YourName]Game project from Lesson 12.",
      "Design a small explosion sprite in the Sprite Editor (a burst/star shape works well) in an empty slot, and a second \"flash\" version of your enemy sprite (the same silhouette, recolored bright white) in another empty slot - note both slot numbers.",
    ],
    level1: [
      "TIC-80's code can't pause mid-frame, so this week's delay works differently: instead of removing a hit enemy from your enemies table immediately, give it a flash countdown field and remove it once that counter reaches 0.",
      "In the bullets loop's hit branch, right after the existing sound/score/win-check lines, add e.flash = 6 to the enemy that was hit (code below) - do NOT remove it from the table yet.",
      "Add a small explosions table, and table.insert an entry (with its own short countdown) at the hit position - this is independent of the enemy's own flash countdown.",
      "Add a new update loop (runs every frame, before drawing): count down every enemy's flash field and every explosion's countdown, removing each from its table once it reaches 0.",
      "In your drawing code, draw the flash sprite instead of the normal enemy sprite whenever e.flash is set, and draw each active explosion's sprite at its position.",
      "Press Esc, type run, press Enter, then play through a full round - each hit should flash the enemy briefly, and a small burst should appear at that spot for a moment.",
    ],
    level1Code: [
      "-- bullets loop's hit branch (revised):",
      "score = score + 10",
      "enemies_remaining = enemies_remaining - 1",
      "sfx(2)",
      "@@ e.flash = 6",
      "@@ table.insert(explosions, {x=e.x, y=e.y, t=12})",
      "if enemies_remaining <= 0 then",
      " if wave >= total_waves then",
      "  game_active = false",
      "  has_won = true",
      "  sfx(3)",
      " else",
      "  wave = wave + 1",
      "  enemies_remaining = 5",
      "  sfx(6)",
      "  spawn_wave()",
      " end",
      "end",
      "",
      "-- new update loop (each frame, before drawing):",
      "@@ for i=#enemies,1,-1 do",
      "@@  local e = enemies[i]",
      "@@  if e.flash then",
      "@@   e.flash = e.flash - 1",
      "@@   if e.flash <= 0 then table.remove(enemies, i) end",
      "@@  end",
      "@@ end",
      "@@ for i=#explosions,1,-1 do",
      "@@  explosions[i].t = explosions[i].t - 1",
      "@@  if explosions[i].t <= 0 then table.remove(explosions, i) end",
      "@@ end",
      "",
      "-- drawing (per enemy):",
      "@@ if e.flash then spr(FLASH_SPRITE, e.x, e.y, 14) else spr(ENEMY_SPRITE, e.x, e.y, 14) end",
    ],
    level2: [
      "Play a full round: every single hit shows a flash and an explosion, with no enemy left stuck mid-flash.",
      "Confirm score, wave-clear, and win/lose all still happen at exactly the moments they did last week - only each enemy's actual table.remove() is delayed, not the scoring logic.",
      "Confirm the explosions table never grows without bound - each entry's countdown reaches 0 and gets removed on its own.",
    ],
    level3: [
      "Visual: cycle the explosion through 2-3 different sprite frames across its 12-frame lifetime instead of one static sprite, for a simple hand-animated burst.",
      "Visual: instead of a flat flash sprite, alternate between the flash sprite and the normal sprite every couple of frames while e.flash is active, for a flicker instead of a solid flash.",
      "Structure: notice the explosions table knows nothing about score, lives, or waves - it's a fully self-contained piece of state, the same discipline as this course's bullets table.",
    ],
    trouble: [
      "Enemy vanishes instantly, no flash visible: confirm e.flash = 6 was actually added, and that the table.remove() for a hit enemy no longer happens in the hit branch itself.",
      "Enemy freezes on screen forever, never removed: confirm the new update loop is actually being called every frame from TIC(), and that it counts down and removes correctly.",
      "Explosion sprite never appears: confirm FLASH_SPRITE/explosion sprite slot numbers in your drawing code match what you actually drew in the Sprite Editor.",
    ],
    resource: "Student Resource List > TIC-80 section, or github.com/nesbox/TIC-80/wiki",
  },
  {
    engine: "001 Game Creator (Windows only)", file: "001GameCreator",
    setup: [
      "Open your [YourName]Game project from Lesson 12.",
      "Create a new Actor Template named Explosion, using explosion_placeholder.png as its Graphics.",
    ],
    level1: [
      "On the enemy Actor's \"Collided with actor\" Trigger, right after the existing sound/score/win-check actions, add Actor – Flash (a real, built-in action that flashes a color on the Actor for a set duration - set a short duration, e.g. 0.2 seconds).",
      "In the same action list, add Spawn Actor(Explosion) at the enemy's current position - this happens immediately and is fully independent of everything else.",
      "Leave the enemy's existing Actor – Destroy/Revive(Destroy) action exactly where it already is, unchanged - in this engine, the flash and the destroy happen close together rather than with a manual delay between them (see the note below).",
      "If your version supports a Lifetime/Duration property when spawning an Actor, set the Explosion's to a short value (e.g. 0.3 seconds) so it removes itself automatically.",
      "Save, then Play/Test and play through a full round - each hit should show a small burst at that spot; the enemy's own flash may or may not be fully visible depending on your version (see note below).",
    ],
    level1Code: [
      "enemy Actor Trigger: Collided with actor (revised) ->",
      "  If(game_active = 1)",
      "    Variable – Modify Value(score, Add, 10)",
      "    Variable – Modify Value(enemies_remaining, Subtract, 1)",
      "    Play Sound(sfx_hit.wav)",
      "@@     Actor – Flash(White, Duration: 0.2)",
      "@@     Spawn Actor(Explosion) at (this actor's position)",
      "    If(enemies_remaining <= 0)",
      "      If(wave >= total_waves)",
      "        Variable – Modify Value(game_active, Set, 0)",
      "        Play Sound(sfx_win.wav)",
      "        Message Box(\"You Win! - Press R to Restart\")",
      "      Else",
      "        Variable – Modify Value(wave, Add, 1)",
      "        Variable – Modify Value(enemies_remaining, Set, 5)",
      "        Play Sound(sfx_wave.wav)",
      "        Call Custom Event(SpawnWave)",
      "    Actor – Destroy/Revive(Destroy)",
    ],
    level2: [
      "Play a full round: an explosion appears at every hit and cleans itself up; score, lives, wave, and win/lose all still happen at exactly the moments they did last week.",
      "Confirm Explosion Actors never pile up on screen across a long playthrough.",
      "This engine's flash may complete quickly or be cut short depending on your version - Level 2 here means the explosion effect is consistently visible, even if the enemy's own flash is brief.",
    ],
    level3: [
      "Audio/Visual: if your version supports it, explore a Timer or delay mechanism to hold the enemy's Destroy action for a fraction of a second after Flash starts, so the flash is fully visible before the Actor disappears.",
      "Visual: give the Explosion Actor Template a second, brighter Graphics variant and swap to it partway through its lifetime for a simple two-frame animation.",
      "Structure: notice Explosion knows nothing about score, lives, or waves - it's a fully self-contained Actor, the same discipline as this course's bullets and enemies.",
    ],
    trouble: [
      "No flash visible at all: this is a known limitation in some versions when Destroy fires in the same action list right after Flash - the explosion effect is this engine's primary required visual this week; a fully-visible enemy flash is a Level 3 stretch, not a Level 1 requirement.",
      "Explosion never appears: confirm the Explosion Actor Template was actually created with a Graphics asset assigned, and that Spawn Actor references it by the correct name.",
      "Explosions never disappear: confirm a Lifetime/Duration was set when spawning, or add your own cleanup Trigger if your version requires one.",
    ],
    resource: "001gamecreator.com/wiki/, Student Resource List > 001 Game Creator",
  },
  {
    engine: "Unreal Engine (optional advanced track)", file: "Unreal",
    setup: [
      "Open your [YourName]Game project from Lesson 12.",
      "Import enemy_invader_white.png (this lesson's Assets folder) into the Content Browser, then build M_Enemy_White the same way Lesson 4 built M_Enemy_Red - a new Material, Shading Model = Unlit, a Texture Sample using enemy_invader_white.png wired straight into Emissive Color. No Color parameter needed this time - unlike M_Enemy_Red, this Material exists purely to be swapped in as a whole for the flash, the same way M_Player_Red and friends were back in Lesson 2's Recolor.",
      "Import explosion_placeholder.png into the Content Browser, then build M_Explosion: a new Material, Shading Model = Unlit, and Blend Mode = Masked (Details panel, right below Shading Model) - Masked lets parts of a texture render fully see-through instead of showing as a solid rectangle, which a plain Opaque Unlit material can't do. Add a Texture Sample using explosion_placeholder.png, wire its RGB output into Emissive Color and its Alpha output into Opacity Mask.",
      "Create a new Actor Blueprint, BP_Explosion, using a Plane Static Mesh Component (Place Actors panel's Basic Shapes, same built-in set as Cube and Sphere - no download needed) with M_Explosion assigned to it. A Plane is a flat quad, the natural fit for showing a 2D sprite texture face-on to the top-down Orthographic Camera from Lesson 2, unlike a Cube or Sphere which would show the image wrapped oddly around a 3D volume.",
      "In BP_Explosion's Event Graph: BeginPlay -> a Timeline (0.3 seconds) driving the Actor's Scale from small to large -> On Timeline Finished -> Destroy Actor - it cleans itself up automatically.",
    ],
    level1: [
      "In HandleEnemyDestroyed (from Lesson 11/12), right after the existing sound/score updates, add Spawn Actor from Class(BP_Explosion) at the enemy's location - this happens immediately and independently of everything else.",
      "Swap the enemy's own Material to M_Enemy_White with a Set Material node (Material Index 0) - the same real sprite-swap flash every other engine uses this week, just reached through Unreal's Material system - then add a Delay(0.1) node before the rest of the graph continues. There's no need to set it back afterward: the enemy is destroyed a moment later anyway.",
      "Everything after the Delay (EnemiesRemaining update, the win-check nested Branch, Destroy Actor on the enemy) stays exactly as it was - just running a tenth of a second later in the same graph.",
      "Play in Editor and play through a full round - each hit should flash the enemy briefly, and a small shape should scale up and disappear at that spot.",
    ],
    level1Code: [
      "Custom Event HandleEnemyDestroyed (revised) ->",
      "  Play Sound 2D(sfx_hit.wav)",
      "@@   Spawn Actor from Class(BP_Explosion, Transform = enemy's current Transform)",
      "@@   Set Material(Self, Material Index 0, M_Enemy_White)",
      "@@   Delay(0.1)",
      "  EnemiesRemaining = EnemiesRemaining - 1",
      "  Score = Score + 10",
      "  Call UpdateHUD(HUDWidget, Score, Lives, Wave)",
      "  Branch(EnemiesRemaining <= 0) -> True:",
      "    Branch(Wave >= TotalWaves) -> True:",
      "      GameActive = false",
      "      Play Sound 2D(sfx_win.wav)",
      "      Call SetStatus(HUDWidget, \"You Win! Press R to Restart\")",
      "    False:",
      "      Wave = Wave + 1",
      "      EnemiesRemaining = 5",
      "      Play Sound 2D(sfx_wave.wav)",
      "      Call UpdateHUD(HUDWidget, Score, Lives, Wave)",
      "      Call SpawnWave",
      "  Destroy Actor (the enemy)",
    ],
    level2: [
      "Play a full round: every single hit shows a flash and an explosion, with no enemy left stuck mid-flash.",
      "Confirm score, wave-clear, and win/lose all still happen at exactly the moments they did last week - Delay only pauses this ONE execution wire, nothing else in the level pauses.",
      "Confirm BP_Explosion Actors never pile up in the World Outliner - each one destroys itself via its own Timeline, with no help from the enemy.",
    ],
    level3: [
      "Visual: instead of an instant Set Material snap, build M_Enemy_Flash with both enemy_invader_red.png and enemy_invader_white.png as separate Texture Samples, blended by a Lerp node driven by a scalar Blend Parameter, and animate that parameter from 1 (white) back down to 0 (red) across a Timeline instead of relying on the Delay - a genuine cross-fade instead of a hard cut.",
      "Visual: add a second Timeline track to BP_Explosion driving a new Opacity scalar Parameter on M_Explosion from 1 down to 0 as the shape scales up, so it fades out instead of popping away when destroyed - this needs M_Explosion's Blend Mode changed from Masked to Translucent first (Masked can only fully show or fully hide a pixel, not fade it), set through a Dynamic Material Instance the same way BP_Enemy's Color parameter works back in Lesson 4.",
      "Structure: notice BP_Explosion knows nothing about score, lives, or waves - it's a fully self-contained Actor, the same discipline as this course's bullets and enemies.",
    ],
    trouble: [
      "Enemy vanishes instantly, no flash visible: confirm the Delay(0.1) node was actually added, and Destroy Actor comes AFTER it, not before.",
      "Enemy renders solid black on the flash instead of white: confirm M_Enemy_White exists as its own separate Material (Texture Sample -> Emissive Color, with enemy_invader_white.png actually assigned), and that Set Material is pointing at M_Enemy_White, not accidentally back at M_Enemy_Red.",
      "Explosion never appears: confirm BP_Explosion is actually referenced correctly in Spawn Actor from Class, and that its Timeline is set to auto-play on BeginPlay.",
      "Explosion appears as a plain gray square instead of the burst shape, or doesn't appear at all: confirm M_Explosion's Texture Sample has both its RGB output wired to Emissive Color AND its Alpha output wired to Opacity Mask, that explosion_placeholder.png is actually assigned as its Texture, and that the Material's Blend Mode is actually set to Masked, not left on the default Opaque.",
      "Explosion doesn't clean itself up: confirm its Timeline's Finished pin is actually wired to Destroy Actor.",
    ],
    resource: "dev.epicgames.com/community/learning, Student Resource List > Unreal",
    altPath: {
      title: "C++ (code, optional advanced track)",
      intro: "The same flash-then-explode idea works in C++ using a Timer Handle in place of a Blueprint Delay node.",
      steps: [
        "Spawn ABPExplosion and call SetMaterial() on the enemy's mesh component to swap in M_Enemy_White at the top of your kill-handling function, then use GetWorldTimerManager().SetTimer() with a 0.1-second delay to call a second function containing the rest of the existing kill logic (EnemiesRemaining update, win-check, Destroy).",
      ],
      note: "This mirrors the Blueprint path's Delay node exactly - same pause, just implemented with a Timer Handle instead.",
    },
  },
];

handoutData.forEach(d => jobs.push([buildHandout(d), `Lesson_13_Handout_${d.file}.docx`]));

// =========================================================================
// TEACHER'S KEYS
// =========================================================================
function buildKey(data) {
  const children = [
    brand.crestParagraph(1.2, { after: 140 }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "Lesson 13 Teacher's Key: A Hit That Reacts", bold: true, size: 30, color: brand.NAVY })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: data.engine + " - Instructor Reference Only", size: 24, color: brand.NAVY2 })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 }, children: [new TextRun({ text: "VIDEO GAME CREATION", size: 16, bold: true, color: brand.GOLD_TEXT, characterSpacing: 20 })] }),
    h2("What This Lesson Teaches"),
    p(data.teaches),
    h2("Level 1 - Full Worked Solution"),
    ...data.level1.map(s => bullet(s)),
  ];
  if (data.level1Code) children.push(code(data.level1Code));
  if (data.callout) children.push(warnBox(data.callout));
  children.push(...diagram(...ACTIVITY));
  if (ENGINE_DIAGRAMS[data.file]) children.push(...diagram(ENGINE_DIAGRAMS[data.file].file, ENGINE_DIAGRAMS[data.file].w, ENGINE_DIAGRAMS[data.file].h, ENGINE_DIAGRAMS[data.file].caption + " (the Visual path)"));
  children.push(
    h2("Why This Structure"),
    ...data.why.map(s => bullet(s)),
    h2("Level 2 / Level 3 Talking Points"),
    ...data.talkingPoints.map(s => bullet(s)),
    ...(data.level2Code ? [p("Level 2 - complete code:", { bold: true }), code(data.level2Code)] : []),
    ...(data.level3Code ? [p("Level 3 - complete code (all three goals combined):", { bold: true }), code(data.level3Code, "Highlighted lines are the Level 3 additions on top of the Level 1 code.")] : []),
    h2("Common Student Mistakes"),
    ...data.mistakes.map(s => bullet(s)),
  );
  return new Document({
    numbering: numberingConfig,
    styles: stylesBlock,
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      headers: { default: brand.pageHeader("Lesson 13 Key - " + data.engine + " (Instructor Only)") },
      footers: { default: brand.pageFooter() },
      children,
    }]
  });
}

const keyData = [
  {
    engine: "Scratch", file: "Scratch",
    teaches: "Sequencing a visual reaction BEFORE finalizing game-state logic using Scratch's \"wait\" block, and spawning a fully independent visual effect via broadcast - the first lesson where the enemy's removal is deliberately delayed relative to when it was hit.",
    level1: [
      "The Explosion sprite is a completely separate, self-contained script - it never touches score, lives, or wave variables, and its own \"wait 0.2 seconds -> hide\" lifecycle needs no help from the Enemy.",
      "\"broadcast [explosion]\" fires and moves on immediately - Scratch broadcasts never block the sender, which is exactly why the explosion can be triggered without disturbing the flash-then-wait sequence that follows it.",
      "\"broadcast [enemy hit]\" - the one line GameManager actually listens to for score/enemies_remaining/wave-clear - does not move at all. It stays exactly where Lesson 12 left it. The only structural change is adding \"wait 0.1 seconds\" AFTER it and moving \"delete this clone\" to after that wait.",
      "hit_x/hit_y exist because Scratch's broadcast carries no data of its own, and the Enemy is clone-based - \"go to [Enemy v]\" would always go to the Enemy template sprite's own position, never the specific clone that actually got hit. Setting these two shared variables from the clone's own x position/y position right before broadcasting is the standard Scratch technique for passing information along with a broadcast.",
      "The flash itself is a genuine costume swap (switch costume to [flash]), not \"set [color] effect\" - Scratch's color effect shifts hue around the color wheel rather than blending toward white, so it was never capable of producing a true white flash on a colored sprite in the first place, a different-looking version of the same lesson Lesson 2's Recolor and the other seven engines' white-flash fix already taught: a reliable exact color needs a genuine swap, not a blend/effect.",
    ],
    why: [
      "Keeping the explosion as a broadcast-triggered, fully independent script (rather than something the Enemy waits on) means a slow or buggy explosion animation could never accidentally freeze the actual game logic - a good habit even at this small scale.",
      "This is the first lesson where 'wait' pauses something that MATTERS (delaying a state change) rather than just pacing a visual (Lesson 2's beep-beep) - but notice it's delaying the LEAST important thing happening in this branch (the enemy's own visual removal), not the GameManager broadcast that actually matters. That ordering is the whole lesson.",
      "hit_x/hit_y are the simplest fix for Scratch's \"broadcasts carry no data\" limitation - shared variables, set immediately before the broadcast and read immediately after it's received, are the standard pattern any time one sprite needs to hand a value to another through a broadcast.",
    ],
    talkingPoints: [
      "Ask students to trace, step by step, what happens between a bullet touching an enemy and the enemy actually disappearing now - sound, explosion, flash, broadcast [enemy hit] (GameManager updates score/wave immediately), THEN wait, THEN delete this clone. A good comprehension check for sequencing.",
      "For strong students: ask what would happen if \"broadcast [enemy hit]\" were accidentally moved to AFTER \"wait 0.1 seconds\" instead of staying before it - score and wave-clear would lag 0.1 seconds behind the visuals, which is exactly the mistake this lesson is designed to avoid.",
      "Ask students what would happen with two enemies hit in quick succession if hit_x/hit_y didn't exist and Explosion just used \"go to [Enemy v]\" instead - every explosion would appear at the same spot (wherever the Enemy template sprite happens to sit), regardless of which clone was actually hit.",
    ],
    mistakes: [
      "Moving \"broadcast [enemy hit]\" to AFTER the wait instead of leaving it where it was, which delays score/wave/win-check for no reason and contradicts this lesson's central rule.",
      "Forgetting to reset \"switch costume to [normal]\" somewhere in the enemy's spawn script, causing a freshly spawned enemy to start already showing its flash costume.",
      "Placing \"delete this clone\" BEFORE the wait instead of after, which defeats the whole point (the enemy would still vanish instantly, no visible flash).",
      "Using \"go to [Enemy v]\" in Explosion's script instead of \"go to x: (hit_x) y: (hit_y)\" - this compiles and runs with no error, but every explosion appears at the Enemy template sprite's own position instead of wherever the actual clone was hit.",
      "Using \"set [color] effect to 100\" for the flash instead of a costume swap - looks like a reasonable guess by analogy with other engines' tint properties, but Scratch's color effect is a hue rotation, not a brightness blend, so it does not produce white.",
      "(Level 3 flicker) Using \"next costume\" to toggle the flash after adding a third costume to Enemy for some other purpose - with only two costumes, each clone starting on normal, \"next costume\" is a reliable toggle; with three or more it starts cycling through all of them instead of flashing, and explicit \"switch costume to [name]\" blocks become necessary again.",
    ],
  },
  {
    engine: "Godot Engine", file: "Godot",
    teaches: "Using Godot 4's await keyword to pause a single function mid-execution without freezing anything else - a genuinely new language feature this course hasn't needed until now, introduced because this is the first moment a function needs to do something, then wait, then finish.",
    level1: [
      "await get_tree().create_timer(0.1).timeout pauses ONLY this specific call of _on_hitbox_area_entered() - every other node, script, and function in the game keeps running normally.",
      "The explosion is instantiated and added to the scene BEFORE the await, so it starts playing out immediately and independently, with its own Timer managing its own cleanup.",
      "destroyed.emit() stays unchanged from Lesson 4/7 and runs BEFORE the await, so score/wave/win-check happen at exactly the same instant as last week. Only queue_free() moves to after the await - that is the one and only line actually delayed.",
      "hide() is removed this week - the Enemy needs to stay VISIBLE now so the new flash can actually be seen, a genuine, deliberate reversal of the hide-it-immediately-so-the-sound-can-finish technique Lesson 4's Level 3 established and Lesson 12 made mandatory.",
      "The old await $Hit.finished is replaced by await get_tree().create_timer(0.1).timeout - the function still waits for something before queue_free(), it's just waiting on the new flash timer instead of the sound now. $Hit.play() still runs immediately, so the hit sound still plays; it just isn't explicitly waited on anymore, so a hit sound longer than roughly 0.1 seconds could get cut off where it never could before.",
    ],
    why: [
      "await is the right tool here specifically because the pause needs to happen INSIDE an existing function, without duplicating or restructuring the surrounding collision-detection code - a much smaller change than GameMaker or TIC-80 need for the same idea, since GDScript supports pausing execution directly.",
      "Giving the explosion its own scene with its own Timer (rather than having the Enemy manage the explosion's lifetime) keeps every object responsible for cleaning up only itself - the same discipline bullets and enemies have followed all course.",
      "The flash swaps texture rather than tinting modulate white, for the same reason Lesson 2's Recolor swaps sprites instead of tinting them: modulate multiplies against the sprite's existing color, and multiplying any color by white is a no-op - our enemy sprite is opaque red, so a white modulate tint would produce zero visible change.",
      "Replacing await $Hit.finished with await get_tree().create_timer(0.1).timeout (and dropping hide()) is a deliberate trade, not an oversight: last week's technique optimized for \"let the sound finish, don't show anything broken-looking while it does\" by hiding the Enemy immediately; this week's goal is the opposite - keep the Enemy visibly on screen, flashing, specifically so the flash can be seen. The two techniques can't both be satisfied by the same wait, so this lesson picks visibility over guaranteeing the sound's full length.",
    ],
    talkingPoints: [
      "Ask students to explain, in their own words, why await here doesn't freeze the whole game the way a bug sometimes might - because it only pauses the specific function call it's written inside, not the entire engine.",
      "For students comparing engines: point out that Unity's Coroutine and Godot's await solve the identical problem (pause mid-function) with similar underlying mechanisms, while GameMaker and TIC-80 need a genuinely different structural approach (splitting into two events/checks) because their languages don't support pausing mid-script at all.",
      "Ask students why hide() had to come out this week even though it worked fine before - a concrete example of a technique that was exactly right for one problem (don't let the sound look broken) becoming exactly wrong for the next one (we now want the Enemy visible).",
    ],
    mistakes: [
      "Forgetting the await keyword and just calling get_tree().create_timer(0.1).timeout without it - this creates the timer but doesn't actually pause anything, so the function continues immediately.",
      "Instantiating the explosion AFTER the await instead of before, delaying the visual effect for no reason.",
      "Not guarding against a second bullet hitting the same enemy while it's mid-await, causing a double-destroyed.emit() call - freeing the bullet and disabling the Hitbox immediately (both before the await) is what prevents this.",
      "Calling area.queue_free() directly instead of area.get_parent().queue_free() - area IS the bullet's own Hitbox child node, not the Bullet scene's root. Destroying only the Hitbox leaves the actual Bullet (sprite, movement script, everything) still alive and on screen, just no longer able to detect collisions - an easy mistake to make since \"area\" sounds like it could mean the whole bullet.",
      "Checking area.is_in_group(\"bullets\") before acting on a hit - this course's Godot bullets were never added to a group by that name at any point in Lessons 1-12, so a check like this silently always fails and the Enemy would never respond to being hit at all. Godot's dedicated-Hitbox design doesn't need a group check in the first place: the Enemy's own Hitbox Area2D only ever detects whatever its collision layers/masks let it detect, which in this project's setup is already just bullets.",
      "Explosions that appear but never disappear: two separate causes, both worth checking. The Timer's Autostart may be left off in the Inspector - Wait Time and One Shot don't start the countdown by themselves. Or explosion.tscn's own root node may be missing its own script entirely - enemy.gd only ever spawns the explosion and has no way to reach back into it later, so without a _ready() on the explosion itself connecting $Timer.timeout to queue_free(), nothing is ever listening for the timer to finish. Also confirm Timer is a DIRECT CHILD of whichever node the script is attached to (not nested under some other wrapper node) - $Timer only resolves a direct child, not a grandchild, which is an easy structural mistake if a student adds an extra Node2D above the Sprite2D instead of making the Sprite2D itself the scene's root.",
    ],
  },
  {
    engine: "Unity", file: "Unity",
    teaches: "Introducing Coroutines - Unity's built-in tool for pausing a function mid-execution using yield return, without freezing the rest of the game - genuinely new this week, and directly motivated by needing exactly this capability for the first time. Also introduces calling StartCoroutine() on a DIFFERENT object's MonoBehaviour than the one detecting the event, so the pause happens on the object actually being delayed.",
    level1: [
      "Hit detection does not move. Bullet.cs's OnTriggerEnter2D has owned this since Lesson 4 (checking other.CompareTag(\"Enemy\")) and still does - nothing about Lesson 13 changes WHO detects a hit, only what happens to the Enemy afterward.",
      "HandleHit() lives on Enemy.cs, not Bullet.cs, and is a Coroutine (IEnumerator return type) rather than a plain function - this is required because yield return WaitForSeconds() only works inside a Coroutine. It lives on Enemy specifically because Enemy is the object being delayed; Bullet is destroyed immediately and can't be the one doing the waiting.",
      "Bullet.cs starts Enemy's Coroutine on Enemy's own instance - enemy.StartCoroutine(enemy.HandleHit()), not StartCoroutine(enemy.HandleHit()) - a Coroutine always runs on whichever MonoBehaviour StartCoroutine() is called on, so calling it on enemy (not on this/Bullet) is what lets the Enemy keep flashing after the Bullet that hit it is already gone.",
      "hitSound and GameManager.RegisterKill() both stay in Bullet.cs's OnTriggerEnter2D, running immediately, exactly as before - score/sound/wave/win-check happen at exactly the same instant as Lesson 4/7, completely unchanged. Only the Enemy's own Destroy(gameObject), inside its own HandleHit(), moves to after the yield - that is the one and only thing actually delayed.",
      "other.enabled = false runs in Bullet.cs, disabling the Enemy's Collider2D the instant it's hit, before enemy.StartCoroutine(...) is even called - this is the actual double-hit guard this week. Because the Enemy no longer disappears instantly, it would otherwise sit there, still collidable, for the full 0.1 seconds while flashing - long enough for a second overlapping bullet to trigger a second hit on the exact same enemy.",
      "hitSound now plays via Camera.main.transform.position rather than Lesson 4's original transform.position - PlayClipAtPoint() always spawns a 3D-blend temporary audio source with real distance rolloff, so a sound played at the enemy's own position can end up nearly inaudible depending on camera distance. Every other round-ending sound in this course (winSound, waveClip, gameOverSound, lifeLostSound) already used Camera.main.transform.position from the moment it was introduced; hitSound is corrected to match as of this lesson.",
    ],
    why: [
      "Coroutines are the right tool here specifically because the pause needs to happen on the Enemy without restructuring Bullet's own hit-detection - a much smaller change than GameMaker or TIC-80 need for the same idea.",
      "Keeping hit detection on Bullet.cs (rather than moving it to Enemy.cs, which an earlier draft of this lesson mistakenly did) preserves the single, unambiguous rule this course has used since Lesson 4: only Bullet's OnTriggerEnter2D ever calls GameManager.RegisterKill(). Splitting detection and delayed-removal across two objects is fine; splitting WHO detects the hit is not, and would quietly contradict every lesson before this one.",
      "Giving the explosion prefab its own Destroy(gameObject, 0.3f) call in its own Start() (rather than having the Enemy manage its lifetime) keeps every object responsible for cleaning up only itself - the same discipline bullets and enemies have followed all course.",
      "The flash swaps sprite rather than tinting spriteRenderer.color white, for the same reason Lesson 2's Recolor swaps sprites instead of tinting them: color multiplies against the sprite's existing color, and multiplying any color by white is a no-op - our enemy sprite is opaque red, so a white color tint would produce zero visible change.",
      "Moving hitSound's call site to Camera.main.transform.position fixes a real, previously undocumented bug: AudioSource.PlayClipAtPoint() always creates its temporary audio source with 3D spatial blend, so distance from the AudioListener (on the camera) silently attenuates volume no matter what volumeScale argument is passed - volumeScale is a 0-1 percentage of the clip's own volume, not a boost, so it can never compensate for rolloff. Playing it at the camera's own position, exactly like every other round-ending sound already does, sidesteps the problem entirely.",
    ],
    talkingPoints: [
      "Ask students to explain why HandleHit() needs to be IEnumerator instead of void - because yield return can only appear inside a function with that return type, a small but important C# rule worth naming explicitly.",
      "Ask students why HandleHit() is started as enemy.StartCoroutine(enemy.HandleHit()) rather than just StartCoroutine(enemy.HandleHit()) from inside Bullet - because a Coroutine runs on whichever MonoBehaviour StartCoroutine() is called on, and Bullet is about to destroy itself, which would otherwise cancel the Coroutine along with it.",
      "For students comparing engines: Godot's await and Unity's Coroutine solve the identical problem with similar underlying mechanisms, while GameMaker and TIC-80 need a genuinely different structural approach because their languages don't support pausing mid-script at all.",
    ],
    mistakes: [
      "Writing HandleHit() as a regular void function instead of IEnumerator, which won't compile once yield return is added.",
      "Calling StartCoroutine(enemy.HandleHit()) from inside Bullet.cs instead of enemy.StartCoroutine(enemy.HandleHit()) - this compiles, but the Coroutine runs on Bullet, which is destroyed moments later, silently canceling it before the yield ever completes.",
      "Moving hit detection itself onto Enemy's OnTriggerEnter2D instead of keeping it on Bullet's - a tempting-looking shortcut that quietly breaks the \"only Bullet calls RegisterKill()\" rule this course has enforced since Lesson 4.",
      "Forgetting other.enabled = false, allowing a second overlapping bullet to also trigger OnTriggerEnter2D on the same, still-flashing enemy and double-register a kill.",
      "Leaving hitSound's call at transform.position (Lesson 4's original placement) instead of moving it to Camera.main.transform.position - compiles and appears to work, but plays back much quieter than every other sound in the game.",
    ],
  },
  {
    engine: "GameMaker", file: "GameMaker",
    teaches: "Introducing Alarms - GameMaker's built-in 'do something after N steps' mechanism - genuinely new this week, and necessary because GML can't pause mid-event the way Godot's await or Unity's Coroutine can. This requires splitting the hit-handling logic across TWO events for the first time.",
    level1: [
      "obj_bullet's Collision event keeps ALL of its existing logic (sound, score, win-check) completely unchanged and immediate - only instance_destroy(other) is replaced with a flash + an alarm.",
      "obj_enemy's new Alarm 0 event is deliberately tiny - just instance_destroy() - because all the meaningful game-state logic already ran in the Collision event, 6 steps earlier.",
      "obj_explosion is a fully separate object with its own Create-event alarm and its own Alarm 0 event - it manages its own lifetime with zero involvement from obj_enemy or obj_bullet.",
    ],
    why: [
      "Splitting into two events (Collision starts the flash + alarm, Alarm 0 finishes the removal) is the idiomatic GameMaker way to express 'do this, then after a pause, do that' - GML doesn't support blocking waits inside a single event the way Godot or Unity's languages do.",
      "Keeping the win-check/score logic in the Collision event (unchanged) rather than moving it into the Alarm 0 event keeps this week's change small and localized - GameMaker students are learning ONE new concept (Alarms), not restructuring everything they already built.",
      "The flash swaps sprite_index rather than tinting image_blend white, for the same reason Lesson 2's Recolor swaps sprites instead of tinting them: image_blend multiplies against the sprite's existing color, and multiplying any color by white is a no-op - our enemy sprite is opaque red, so a white image_blend would produce zero visible change.",
    ],
    talkingPoints: [
      "Ask students to trace exactly which lines moved and which didn't between Lesson 12 and this week - only instance_destroy(other) changed location (into a new event); everything else is untouched.",
      "For students comparing engines: point out that GameMaker's alarm[0] + Alarm 0 event is conceptually identical to TIC-80's flash-countdown-in-a-table approach this week - both engines lack a blocking wait, so both split 'trigger' and 'finish' into two separate places.",
    ],
    level1Code: [
      "// obj_bullet Collision event with obj_enemy (revised):",
      "audio_play_sound(sfx_hit, 1, false);",
      "@@ instance_create_layer(other.x, other.y, \"Instances\", obj_explosion);",
      "@@ other.sprite_index = spr_enemy_flash;",
      "// Teacher note: if a student has extended this project with their own per-enemy color variation via image_blend (e.g. alternating colors in spawn_enemies()) - not part of this lesson - image_blend is a persistent instance property, not tied to sprite_index. It keeps multiplying against whatever sprite is currently showing, so this line alone does NOT make the flash white for a colored enemy; add other.image_blend = c_white; here too, or the flash will render as a tinted/lighter version of that enemy's own spawn color instead of true white.",
      "@@ other.alarm[0] = 6;",
      "obj_gamemanager.enemies_remaining -= 1;",
      "obj_gamemanager.__dnd_score += 10;",
      "if (obj_gamemanager.enemies_remaining <= 0) {",
      "    if (obj_gamemanager.wave >= obj_gamemanager.total_waves) {",
      "        obj_gamemanager.has_won = true;",
      "        obj_gamemanager.game_active = false;",
      "        audio_play_sound(sfx_win, 1, false);",
      "    } else {",
      "        obj_gamemanager.wave += 1;",
      "        obj_gamemanager.enemies_remaining = 5;",
      "        audio_play_sound(sfx_wave, 1, false);",
      "        spawn_enemies();",
      "    }",
      "}",
      "instance_destroy(self);",
      "",
      "// obj_enemy's NEW Alarm 0 event:",
      "@@ instance_destroy();",
    ],
    mistakes: [
      "Leaving instance_destroy(other) in place alongside the new alarm code, causing the enemy to still vanish instantly (the alarm gets set but never has a chance to fire).",
      "Forgetting to add the new Alarm 0 event to obj_enemy at all - setting alarm[0] does nothing without a matching Alarm event to catch it.",
      "Accidentally moving score/win-check logic INTO the new Alarm 0 event instead of leaving it in the Collision event - this would delay scoring and win detection by 6 steps, which is unnecessary and inconsistent with every other engine this week.",
      "If a student has added their own per-enemy color variation via image_blend: leaving image_blend untouched when swapping to spr_enemy_flash, causing the flash to render as a tinted version of that enemy's own spawn color instead of true white - image_blend is a persistent instance property that keeps applying to whatever sprite is current, independent of sprite_index.",
    ],
    callout: "Some students' projects may have already fixed the \"Stalemate\" bug from Lessons 10-11 (an optional Level 3 goal), which replaces obj_bullet's inline win/wave-advance if/else with a shared wave_cleared() function called from BOTH obj_bullet's hit path and obj_enemy's escape path. This lesson's explosion/flash/alarm code doesn't change either way - it still goes in obj_bullet's Collision event, right before instance_destroy(other) is removed and replaced with the alarm. What differs is only the win/wave-advance block beneath it: a student with wave_cleared() in place will see a single wave_cleared() call where the Handout's inline nested if/else is shown instead. Check each project's actual structure before walking a student through this week's change.",
  },
  {
    engine: "GDevelop", file: "GDevelop",
    teaches: "Using GDevelop's built-in \"Wait X seconds\" action to pause the remaining actions in an event, plus the official Flash extension for a one-line hit-flash - two genuinely new built-in tools this week, both requiring zero custom logic to use correctly.",
    level1: [
      "Wait 0.1 seconds pauses only the REST of this specific event's action list - EnemiesRemaining, Score, and the sound already changed by the time the wait begins, so they're unaffected.",
      "The separate full-win/advance-wave events (from Lesson 11) still key off EnemiesRemaining, which changes immediately in this event - so wave/win timing is completely unaffected by today's changes.",
      "The Explosion object's self-cleanup event (\"has existed for more than 0.3 seconds\") is a fully separate, standalone event - it needs no signal or message from the collision event at all.",
    ],
    why: [
      "GDevelop's Wait action is the right tool here specifically because it pauses in place within a single event's action list, without needing a Coroutine, Alarm, or manual timer variable - the most direct translation of \"do this, pause, then do that\" of any engine this week.",
      "Keeping the Explosion object's cleanup as its own condition-based event (rather than something the collision event manages) keeps every object responsible for cleaning up only itself - the same discipline bullets and enemies have followed all course.",
      "Level 1 deliberately uses the Flash extension's blink action rather than its color-tint action: blink just toggles visibility, so it works no matter what color the Enemy sprite is; a color tint multiplies against the sprite's existing color, and a white tint on our opaque-red Enemy would be a no-op, same underlying issue Lesson 2's Recolor was rewritten to avoid.",
    ],
    talkingPoints: [
      "Ask students to identify exactly which action in the collision event moved (Delete Enemy, to after the Wait) versus which stayed in place (everything else) - a good comprehension check for what's actually new this week.",
      "For students ready for a stretch: point out the Tween behavior confirmed in the Level 3 idea, and discuss how it's a different, more flexible tool than the Flash extension - Flash is for a quick blink or color pulse, Tween is for animating any property (scale, opacity, position) smoothly over time. If a student tries the Flash extension's color-tint action, use it as a chance to talk about why a \"white\" tint doesn't look white on a colored sprite (multiply blend), the same idea behind Lesson 2's sprite-swap Recolor.",
    ],
    mistakes: [
      "Placing Delete Enemy BEFORE the Wait action instead of after, which defeats the whole point (the enemy would still vanish instantly).",
      "Installing the Flash extension but forgetting to add the Flash behavior to Enemy specifically (Behaviors tab > Add a behavior > Flash) - the extension only makes the behavior available project-wide; the blink action still won't appear for Enemy until the behavior is actually attached to it.",
      "Building the Explosion self-cleanup condition incorrectly (e.g. checking the wrong object, or a typo'd name), leaving explosions on screen permanently.",
    ],
  },
  {
    engine: "TIC-80", file: "TIC-80",
    teaches: "Extending each enemy's table entry with a new 'flash' field, and adding a genuinely new per-frame update loop to manage it - TIC-80's version of GameMaker's Alarm, built from the same plain Lua tools (tables, loops, variables) this engine has used all course, since it has no blocking wait either.",
    level1: [
      "e.flash = 6 marks a hit enemy for delayed removal instead of removing it immediately - the enemy stays in the table, just in a new \"flashing\" state.",
      "The new update loop runs every frame from TIC(), counting down every flashing enemy's and every explosion's timer, removing each once it reaches 0 - this is the engine's substitute for a blocking wait.",
      "Score, enemies_remaining, and the win-check all still happen immediately in the hit branch, completely unchanged from Lesson 12 - only the actual table.remove() for the enemy is delayed.",
    ],
    why: [
      "Adding a flash field to each enemy's own table entry (rather than a separate parallel table) keeps each enemy's full state - position, alive-ness, now flash status - in one place, the same 'one entity, one table entry' discipline TIC-80 has used since Lesson 4.",
      "A dedicated explosions table (separate from enemies) is appropriate here because explosions and enemies are genuinely different kinds of things with different lifetimes and different drawing logic - unlike the flash field, which is naturally just an enemy's temporary state.",
    ],
    talkingPoints: [
      "Ask students to trace what happens to a single enemy's table entry across several frames after being hit: e.flash=6, drawn as the flash sprite, decremented each frame, removed at 0 - a good comprehension check for how table-based state persists across frames.",
      "For students comparing engines: point out that TIC-80's flash-countdown-in-a-table and GameMaker's alarm[0]-plus-Alarm-event solve the identical problem - both engines lack a blocking wait, so both split 'trigger' and 'finish' into two separate places in code.",
    ],
    mistakes: [
      "Removing the enemy from the table immediately in the hit branch (old habit from Lesson 4-12), which defeats the whole point - the flash field approach requires NOT removing it there anymore.",
      "Forgetting to call the new update loop from TIC() every frame, leaving flashing enemies and explosions on screen forever.",
      "Drawing logic that doesn't check e.flash at all, so hit enemies never actually show the flash sprite even though the field is being set correctly.",
    ],
  },
  {
    engine: "001 Game Creator (Windows only)", file: "001GameCreator",
    teaches: "Using the confirmed built-in Actor – Flash action and Spawn Actor for a self-managed hit reaction - this engine's version of this week's idea, with an honest, documented limitation around exact flash-then-destroy timing that the other seven engines don't share.",
    level1: [
      "Actor – Flash is a self-contained action - it manages its own color, repeat count, and duration internally, unlike every other engine this week, which needed a manually-authored delay.",
      "Spawn Actor(Explosion) fires immediately and independently, exactly like every other engine's explosion this week - this part of the lesson is fully consistent across all 8 engines.",
      "The enemy's Destroy action is left in its existing position (unchanged from Lesson 7 onward) - this is a deliberate, documented simplification for this engine specifically, not an oversight.",
    ],
    why: [
      "Unlike Godot/Unity's await/Coroutine or GameMaker/TIC-80's alarm/countdown split, 001 Game Creator's confirmed API doesn't include a verified general-purpose 'wait N seconds mid-trigger' action - rather than fabricate one, this lesson keeps Destroy unchanged and treats the explosion effect as the primary, always-reliable visual for this engine.",
      "This mirrors the same honest-uncertainty approach this course has used before (e.g. Lesson 10's choice of a verified manual restart over an unverified built-in one) - a real, if imperfect, engine limitation, clearly labeled as such rather than papered over.",
    ],
    talkingPoints: [
      "Ask students on this engine to actually test whether the flash is visible in their installed version - some versions/settings may show a brief flash even with an immediate Destroy, others may not; either result is expected and fine for Level 1.",
      "For advanced students: if their version DOES expose a Timer or delay mechanism (check the Actions list together), this is a great Level 3 stretch to hold Destroy back briefly, matching what every other engine's Level 1 already does.",
    ],
    mistakes: [
      "Assuming the flash isn't working at all when it's actually just being cut short by the immediate Destroy - the explosion effect, not the enemy's own flash, is what to check first when troubleshooting this engine.",
      "Forgetting to assign a Graphics asset to the new Explosion Actor Template, resulting in an invisible (but otherwise functioning) spawned Actor.",
      "Not setting a Lifetime/Duration on the spawned Explosion (if available), leaving them on screen indefinitely across a long playthrough.",
    ],
  },
  {
    engine: "Unreal Engine (optional advanced track)", file: "Unreal",
    teaches: "Using a Blueprint Delay node to pause a Custom Event graph mid-execution, plus a Timeline-driven BP_Explosion Actor for the visual effect - both genuinely new this week, and a clean, idiomatic Blueprint way to express 'do this, pause, then do that.'",
    level1: [
      "Delay(0.1) pauses only THIS execution wire within HandleEnemyDestroyed - every other Actor, widget, and graph in the level keeps running normally, the same non-blocking behavior as Godot's await and Unity's Coroutine.",
      "BP_Explosion is spawned and the enemy's Material swapped to M_Enemy_White BEFORE the Delay, so both happen immediately; EnemiesRemaining, the win-check Branch, and Destroy Actor are unchanged from Lesson 11/12, just running after the Delay instead of immediately.",
      "The flash is a real Set Material swap to a separate, pre-made Material (M_Enemy_White, built in this week's Setup from the supplied enemy_invader_white.png sprite) rather than a color tint - Set Vector Parameter Value(\"Color\", White) would have been a documented no-op here, since M_Enemy_Red's Color parameter already defaults to White and multiplying by White again changes nothing. This is exactly the trap every other engine's own instructions warn students away from this week (see e.g. Unity Visual Scripting's and GameMaker's own trouble notes).",
      "BP_Explosion's own Timeline (BeginPlay -> scale up -> On Finished -> Destroy Actor) makes it fully self-contained, needing no help from the enemy or level Blueprint to clean itself up.",
    ],
    why: [
      "A Delay node is the right tool here specifically because it pauses in place within an existing Custom Event graph, without restructuring anything else - a much smaller change than GameMaker or TIC-80 need for the same idea, since Blueprint execution wires support pausing directly.",
      "Swapping to a separate white-sprite Material (rather than tinting one Material's color) matches every other engine's actual technique this week - Godot/Unity/GameMaker/GDevelop/TIC-80/001 Game Creator all swap in a genuine white version of the enemy image rather than trying to tint their way there, for the same reason: a color multiply against an already-colored sprite can't produce a true, opaque white flash.",
    ],
    talkingPoints: [
      "Ask students to trace the full execution path through HandleEnemyDestroyed now: sound, spawn explosion, flash Material, Delay, THEN everything from Lesson 11/12 unchanged - a good comprehension check for how a Delay node fits into an existing graph.",
      "For students comparing engines: Godot's await, Unity's Coroutine, and Unreal's Delay node all solve the identical problem with genuinely different underlying mechanisms, while GameMaker and TIC-80 need a structurally different approach (splitting into two events/checks) because their languages don't support pausing mid-script at all. The flash itself, meanwhile, is one of the few techniques that's genuinely identical across all eight engines this week: swap in a real white sprite/Material, don't try to tint one.",
    ],
    mistakes: [
      "Wiring Destroy Actor and the rest of the kill logic BEFORE the Delay node instead of after, which defeats the whole point (the enemy would still vanish instantly).",
      "Forgetting to set BP_Explosion's Timeline to auto-play, so it spawns but never actually animates or destroys itself.",
      "Reaching for Set Vector Parameter Value(\"Color\", White) out of habit from Lesson 4/5, instead of Set Material(M_Enemy_White) - it compiles and runs with no error, but produces no visible flash at all, since White is already the Color parameter's neutral default.",
      "Editing M_Enemy_Red's own asset directly to try to change the look, instead of calling Set Material on the hit enemy - that would restyle every enemy in the level at once, not just the one that was hit.",
    ],
  },
];

// ---- Rule 14: Teacher's Keys carry complete code for all three levels ----
const keyLevel2Default = (c) => [
  c + " Level 2 is verification only - the Level 1 code already produces a working flash and explosion, so no lines change.",
  c + " Checks: play a full round and confirm every single hit flashes and explodes, with no enemy left stuck mid-flash and no explosion left on screen;",
  c + " confirm score/enemies_remaining/wave-clear/win-check all still happen at exactly the same instant they did before this lesson - only the enemy's own final removal is delayed;",
  c + " confirm a second bullet hitting an already-flashing enemy does not double-register a kill.",
];
const keyComment = { "Scratch": "//", "Godot": "#", "TIC-80": "--", "GDevelop": "//", "001GameCreator": "//", "Unreal": "//", "Unity": "//", "GameMaker": "//" };
const keyLevel3 = {
  "Scratch": [
    "// Enemy's touching-Bullet branch - Level 3 flicker (replaces the single costume switch;",
    "// Enemy has exactly two costumes, normal and flash in that order, so once a fresh clone",
    "// starts on normal, three \"next costume\" blocks simply toggle it back and forth - this",
    "// only works as a clean toggle because there are exactly two costumes in that order; if",
    "// Enemy ever gains a third costume, switch back to explicit \"switch costume to [name]\"):",
    "if <touching Bullet?> then",
    "  start sound [sfx_hit]",
    "  set [hit_x] to (x position)",
    "  set [hit_y] to (y position)",
    "  broadcast [explosion]",
    "@@ next costume",
    "@@ wait 0.1 seconds",
    "@@ next costume",
    "@@ wait 0.1 seconds",
    "@@ next costume",
    "  broadcast [enemy hit]",
    "  wait 0.1 seconds",
    "  delete this clone",
    "",
    "// Explosion sprite - Level 1 initialization (unchanged, included for completeness):",
    "when green flag clicked",
    "hide",
    "",
    "// Explosion sprite's own script - Level 3 expanding-burst scale (replaces the static image;",
    "// set size to 100% first, since this is the same Explosion sprite reused every hit, not a",
    "// fresh clone - without the reset, each explosion would start at whatever size the last one",
    "// grew to, getting bigger and bigger across the round instead of resetting each time):",
    "when I receive [explosion]",
    "@@ set size to (100) %",
    "show",
    "go to x: (hit_x) y: (hit_y)",
    "@@ set size to (105) %",
    "@@ wait 0.07 seconds",
    "@@ set size to (110) %",
    "@@ wait 0.07 seconds",
    "@@ set size to (115) %",
    "@@ wait 0.06 seconds",
    "hide",
  ],
  "Godot": [
    "# Enemy's hit-detection function - Level 3 flicker (replaces the single texture swap):",
    "@@ const NORMAL_TEXTURE = preload(\"res://enemy_invader_red.png\")",
    "",
    "func _on_hitbox_area_entered(area):",
    "    area.get_parent().queue_free()",
    "    $Hitbox.set_deferred(\"monitoring\", false)",
    "    $Hit.play()",
    "    var explosion = explosion_scene.instantiate()",
    "    explosion.global_position = global_position",
    "    get_tree().current_scene.add_child(explosion)",
    "    texture = FLASH_TEXTURE",
    "@@     await get_tree().create_timer(0.03).timeout",
    "@@     texture = NORMAL_TEXTURE",
    "@@     await get_tree().create_timer(0.03).timeout",
    "@@     texture = FLASH_TEXTURE",
    "    destroyed.emit()",
    "@@     await get_tree().create_timer(0.04).timeout",
    "    queue_free()",
    "",
    "# explosion.tscn's own script - Level 3 expanding-scale animation (added to its existing _ready()):",
    "extends Sprite2D",
    "",
    "func _ready():",
    "    $Timer.timeout.connect(_on_timer_timeout)",
    "@@     var tween = create_tween()",
    "@@     tween.tween_property(self, \"scale\", Vector2(1.5, 1.5), 0.2)",
    "",
    "func _on_timer_timeout():",
    "    queue_free()",
  ],
  "Unity": [
    "// Enemy.cs - Level 3 flicker version of HandleHit():",
    "@@ public Sprite normalSprite;",
    "",
    "public IEnumerator HandleHit() {",
    "    Instantiate(explosionPrefab, transform.position, Quaternion.identity);",
    "    spriteRenderer.sprite = flashSprite;",
    "@@     yield return new WaitForSeconds(0.03f);",
    "@@     spriteRenderer.sprite = normalSprite;",
    "@@     yield return new WaitForSeconds(0.03f);",
    "@@     spriteRenderer.sprite = flashSprite;",
    "    yield return new WaitForSeconds(0.04f);",
    "    Destroy(gameObject);",
    "}",
    "",
    "// Explosion prefab's own script - Level 3 expanding-scale animation:",
    "void Start() {",
    "    Destroy(gameObject, 0.3f);",
    "}",
    "",
    "@@ void Update() {",
    "@@     transform.localScale += Vector3.one * Time.deltaTime * 2f;",
    "@@ }",
  ],
  "GameMaker": [
    "// obj_bullet's Collision event is unchanged from Level 1.",
    "",
    "// obj_enemy's Step event (NEW) - Level 3 flicker across the existing 6-step alarm window:",
    "@@ if (alarm[0] > 0 && alarm[0] mod 2 == 0) {",
    "@@     sprite_index = spr_enemy_flash;",
    "@@ } else if (alarm[0] > 0) {",
    "@@     sprite_index = spr_enemy_normal;",
    "@@ }",
    "",
    "// obj_enemy's Alarm 0 event (unchanged from Level 1):",
    "instance_destroy();",
    "",
    "// obj_explosion's Step event (NEW) - Level 3 expanding-burst scale:",
    "@@ image_xscale += 0.08;",
    "@@ image_yscale += 0.08;",
    "",
    "// Teacher note: if a student completes this growing-explosion goal, the recommended",
    "// fix for the \"it looks like it's traveling\" artifact is to set BOTH obj_explosion's",
    "// AND obj_enemy's sprite origin to Middle Center (Image Editor > Origin), not just",
    "// the explosion's. A top-left origin grows asymmetrically (new pixels only add right",
    "// and down), which reads as drift; centering fixes that correctly rather than papering",
    "// over it. This is the standard convention for a top-down mover/rotator/scaler anyway -",
    "// top-left is only the sprite-import default, kept mainly for UI/HUD elements and",
    "// tile/background art that are naturally placed by a corner, not a center.",
    "// Changing the origin shifts what x/y MEAN for that object, so expect to retune:",
    "//   - spawn_enemies()'s instance_create_layer coordinates (each enemy will visually",
    "//     jump up-and-left by half its sprite's width/height once its origin centers);",
    "//   - any escape/boundary check comparing an enemy's y to a screen edge (it was",
    "//     tuned against the sprite's top edge touching that line, not its center);",
    "//   - the explosion's own spawn position in obj_bullet's Collision event - once",
    "//     obj_enemy's origin is centered, other.x/other.y ARE the enemy's visual center,",
    "//     so any bbox-centering math added to fix the earlier offset can be removed.",
  ],
  "GDevelop": [
    "(bullet-enemy collision event - unchanged from Level 1, still uses the Flash extension's blink action)",
    "Condition: Bullet is in collision with Enemy",
    "Action: Score = Score + 10",
    "Action: EnemiesRemaining = EnemiesRemaining - 1",
    "Action: Play a sound (sfx_hit.wav)",
    "Action: Create object Explosion at Enemy.X(), Enemy.Y()",
    "Action: Flash visibility (blink) of Enemy, Duration 0.3",
    "Action: Delete Bullet",
    "Action: Wait 0.1 seconds",
    "Action: Delete Enemy",
    "",
    "(Explosion's Create event - Level 3 expanding-burst Tween, NEW; add the Tween behavior to Explosion first: Behaviors tab > Add a behavior > Tween)",
    "@@ Action: Start object scale Tween for Explosion, from 0.5 to 1.5, over 0.3 seconds, easing Linear",
    "",
    "(separate event, self-cleanup - unchanged from Level 1)",
    "Condition: Explosion has existed for more than 0.3 seconds",
    "Action: Delete Explosion",
  ],
  "TIC-80": [
    "-- new update loop (each frame, before drawing) - Level 3 explosion animation added:",
    "for i=#enemies,1,-1 do",
    " local e = enemies[i]",
    " if e.flash then",
    "  e.flash = e.flash - 1",
    "  if e.flash <= 0 then table.remove(enemies, i) end",
    " end",
    "end",
    "for i=#explosions,1,-1 do",
    " local ex = explosions[i]",
    " ex.t = ex.t - 1",
    "@@  ex.frame = 1 + math.floor((12 - ex.t) / 4) % 3",
    " if ex.t <= 0 then table.remove(explosions, i) end",
    "end",
    "",
    "-- drawing (per enemy) - Level 3 flicker (replaces the plain flash-vs-normal check):",
    "@@ if e.flash and e.flash % 2 == 0 then",
    "@@  spr(FLASH_SPRITE, e.x, e.y, 14)",
    "@@ else",
    "  spr(ENEMY_SPRITE, e.x, e.y, 14)",
    "@@ end",
    "",
    "-- drawing (per explosion) - Level 3 multi-frame burst animation:",
    "@@ spr(EXPLOSION_SPRITE + ex.frame, ex.x, ex.y, 14)",
  ],
  "001GameCreator": [
    "enemy Actor Trigger: Collided with actor - Level 3 (holds Destroy back briefly so Flash is fully visible):",
    "  If(game_active = 1)",
    "    Variable – Modify Value(score, Add, 10)",
    "    Variable – Modify Value(enemies_remaining, Subtract, 1)",
    "    Play Sound(sfx_hit.wav)",
    "    Actor – Flash(White, Duration: 0.2)",
    "    Spawn Actor(Explosion) at (this actor's position)",
    "    If(enemies_remaining <= 0)",
    "      (win/wave-advance logic, unchanged from Level 1)",
    "@@     Timer – Start(0.2 seconds) -> On Complete: Call Custom Event(FinishEnemyDestroy)",
    "",
    "@@ Custom Event: FinishEnemyDestroy ->",
    "@@   Actor – Destroy/Revive(Destroy)",
    "@@ (Actor – Destroy/Revive(Destroy) moves out of the collision Trigger and into this new Custom Event, so it fires after the Timer instead of in the same instant as Flash.)",
    "",
    "@@ Explosion Actor Template's own Trigger: On Create -> (Level 3 two-frame animation)",
    "@@   Timer – Start(0.15 seconds) -> On Complete: Actor – Change Graphics(Explosion_Bright)",
  ],
  "Unreal": [
    "// M_Enemy_Flash cross-fade - Level 3 (replaces the hard Set Material snap):",
    "Custom Event HandleEnemyDestroyed (revised) ->",
    "  Play Sound 2D(sfx_hit.wav)",
    "  Spawn Actor from Class(BP_Explosion, Transform = enemy's current Transform)",
    "@@   Create Dynamic Material Instance(M_Enemy_Flash) -> Set Material(Self, Material Index 0, DynamicMat)",
    "@@   Timeline(0.1s, \"FlashFade\") driving DynamicMat.Set Scalar Parameter Value(\"Blend\", 1 -> 0)",
    "  Delay(0.1)",
    "  EnemiesRemaining = EnemiesRemaining - 1",
    "  Score = Score + 10",
    "  Call UpdateHUD(HUDWidget, Score, Lives, Wave)",
    "  Branch(EnemiesRemaining <= 0) -> True: ... False: ... (unchanged from Level 1)",
    "  Destroy Actor (the enemy)",
    "",
    "// BP_Explosion - Level 3 fade-out (M_Explosion switched from Masked to Translucent, via a Dynamic Material Instance):",
    "BeginPlay ->",
    "@@   Create Dynamic Material Instance(M_Explosion) -> Set Material(Mesh, DynamicMat)",
    "  Timeline(\"Grow\", 0.3s) driving Scale (small -> large)",
    "@@   Timeline(\"Grow\", 0.3s) ALSO driving DynamicMat.Set Scalar Parameter Value(\"Opacity\", 1 -> 0)",
    "  On Timeline Finished -> Destroy Actor",
  ],
};
keyData.forEach(k => {
  const h = handoutData.find(x => x.file === k.file);
  if (!k.level1Code && h && h.level1Code) k.level1Code = h.level1Code;
  if (!k.level2Code) k.level2Code = keyLevel2Default(keyComment[k.file] || "//");
  if (!k.level3Code && keyLevel3[k.file]) k.level3Code = keyLevel3[k.file];
});

keyData.forEach(d => jobs.push([buildKey(d), `Lesson_13_Key_${d.file}.docx`]));

// =========================================================================
// WRITE ALL FILES
// =========================================================================
(async () => {
  for (const [doc, filename] of jobs) {
    const buf = await Packer.toBuffer(doc);
    fs.writeFileSync(filename, buf);
    console.log("wrote", filename);
  }
})();
