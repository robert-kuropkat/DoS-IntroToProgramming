const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, LevelFormat, ExternalHyperlink,
  HeadingLevel, BorderStyle, WidthType, ShadingType, PageNumber, VerticalAlign
, ImageRun } = require("docx");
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
function numbered(text, level = 0, instance = 0) { return new Paragraph({ numbering: { reference: "numbers", level, instance }, spacing: { after: 60 }, children: [new TextRun(text)] }); }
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

// Helper: turn a template-literal block into an array of lines ("@@ " marks highlighted new lines)
const L = (s) => s.replace(/^\n/, "").replace(/\n$/, "").split("\n");

// =========================================================================
// PREP CHECKLIST
// =========================================================================
{
  const doc = new Document({
    numbering: numberingConfig,
    styles: stylesBlock,
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      headers: { default: brand.pageHeader("Lesson 11 Prep Checklist") },
      footers: { default: brand.pageFooter() },
      children: [
        brand.crestParagraph(1.3, { after: 160 }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "Lesson 11 Teacher's Checklist / Prep Guide", bold: true, size: 32, color: brand.NAVY })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "Complete before class", size: 22, color: brand.NAVY2 })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 }, children: [new TextRun({ text: "VIDEO GAME CREATION", size: 16, bold: true, color: brand.GOLD_TEXT, characterSpacing: 20 })] }),

        h2("This Is a Milestone Lesson"),
        p("Once multiple waves work today, the capstone reaches the Level 2 Complete milestone from the Feature-to-Lesson Map - the second of the year's big checkpoints, after Lesson 6's Level 1 MVP. This deserves the same extra celebratory framing Lesson 6 got: a dedicated Milestone Moment discussion, and a real share-out at the end of lab, not just a quick check."),
        checkbox("Read the Teacher's Script's Milestone Moment section before class, and plan to give it genuine time - this is a good one to slow down for."),

        h2("This Week: One Question Becomes Two"),
        p("Since Lesson 6 the win check has asked one question: 'are all the enemies gone?' This week it grows a second: 'AND was that the last wave?' If yes to both, it is a real win. If the enemies are gone but more waves remain, the round continues - a fresh set spawns, and score, lives and game_active are untouched."),
        p("The routine that creates a set of enemies already exists from Lesson 10 (spawn_enemies in Godot, GameMaker and Scratch, SpawnEnemies in Unity). It is now called from a third place: not at launch, not on restart, but by the game itself when a wave is cleared. Every new piece of shared state (wave, total_waves) lives on the GameManager, per Rule 13."),
        checkbox("Read each engine's Handout once before class. Every engine restructures its existing win check into a nested if/else this week."),

        h2("Game State, Again"),
        p("Lesson 10 taught students to audit game state on restart. This week adds new state (wave, total_waves, and for Level 3 an on-screen wave message). Watch for the classic miss: wave not reset on restart, so a game restarted from wave 3 starts at wave 3."),
        checkbox("In your own test project, restart from wave 2 and from wave 3 (after a win and after a loss) and confirm the HUD shows wave 1."),

        h2("The Stalemate Is Back - On Purpose"),
        p("The Stalemate bug from Lesson 10 (an escaped enemy lowers lives but never lowers enemies_remaining, so a round with some kills and some escapes ends with no win, no loss and no restart) is deliberately NOT fixed this week. Waves make it worse: it can now freeze the game at any of the three waves. The goal is for it to become irritating enough that students go back and fix it themselves, so please do not hand them the fix."),
        checkbox("Students who fixed the Stalemate in Lesson 10 Level 3 should confirm their fix still works with waves. Each Key's Level 3 section has a worked, wave-aware version if you need to compare."),
        checkbox("If a student asks why a wave never ends after enemies escaped: name it (the Stalemate), confirm it is real and not a typo, and send them to Lesson 10 Level 3."),

        h2("Self-Contained Lesson Assets"),
        p("No new assets this week - waves reuse the exact same enemy spawn logic and placeholder sprites already in every project."),

        h2("Continuity From Lesson 10"),
        checkbox("Remind students to open their own [YourName]Game project from Lesson 10, not create a new one."),
        checkbox("If a student's Lesson 10 project is lost or broken, have a pre-built \"Lesson 10 complete\" starter available per engine (from the Lesson 10 Teacher's Keys) so they aren't blocked."),

        h2("Engine Verification (active engines)"),
        p("Only Scratch, Godot, GameMaker (script and Visual) and Unity (C#) are in active use this term. The other engines are paused until the book pass and have no Lesson 11 materials in this release."),
        checkbox("Test a full 3-wave playthrough on each active engine before class: clear wave 1 (round continues), clear wave 2 (round continues), clear wave 3 (real win, then R returns to wave 1)."),
        checkbox("Confirm losing the last life mid-wave (at any wave number) still triggers Game Over, not a wave transition."),
        checkbox("Godot: confirm a wave transition spawns enemies with no errors in the Debugger. The next wave is spawned with call_deferred because the wave is cleared in the middle of a collision; if you see a 'flushing queries' error, that call is missing its deferral."),
        checkbox("Unity: confirm the HUD's new Wave Text slot is filled in the Inspector, and that waves spawn (the next wave is requested by a static flag and spawned from GameManager's Update())."),
        checkbox("Scratch: confirm each wave spawns exactly five enemies, never ten (a doubled wave usually means the Enemy sprite's spawn script is still on [start game] as well as [spawn enemies])."),
        checkbox("GameMaker Visual: confirm the else branch of the win check contains all three blocks and that spawn_enemies is called with a Function Call block, not Execute Script."),

        h2("Materials"),
        checkbox("Print or queue digital copies of the Student Handouts for the four active engines (or confirm students can access their engine's version electronically)."),
        checkbox("Have the Teacher's Keys on hand (instructor reference only - do not distribute) in case a student needs a worked example beyond Level 1."),
        checkbox("Bring: demo laptop, projector cable/adapter, handout copies."),

        h2("Known Gotchas This Week"),
        bullet("The most likely mistake: forgetting the wave check entirely, so clearing wave 1 immediately triggers the full win. The win message must NOT appear until wave 3 is cleared."),
        bullet("A close second: the wave-advance branch also resetting score or lives. Only enemies_remaining and wave should change between waves."),
        bullet("Restarting mid-way through wave 2 or 3 must return to wave 1: test it directly, not just from a fresh start."),
        bullet("This is a genuinely exciting lesson to finish - encourage a full 3-wave playthrough as part of the end-of-lesson share-out, with the same energy as Lesson 6's milestone celebration."),
      ]
    }]
  });
  jobs.push([doc, "Lesson_11_Prep_Checklist.docx"]);
}

// =========================================================================
// STUDENT HANDOUTS
// =========================================================================
function diagram(file, widthIn, heightIn, caption) {
  const data = fs.readFileSync(file);
  const kids = [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120, after: caption ? 40 : 160 },
    children: [new ImageRun({ data, transformation: { width: widthIn * 96, height: heightIn * 96 }, type: "png" })] })];
  if (caption) kids.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 160 }, children: [new TextRun({ text: caption, italics: true, size: 16, color: "888888" })] }));
  return kids;
}
const ACTIVITY = ["diagram_activity_wave_flow.png", 5.4, 4.32, "Clearing a wave asks a second question. If it was not the last wave, the game spawns a fresh set of enemies and carries on. The same shape in every engine."];
const ENGINE_DIAGRAMS = {
  GameMaker: { file: "diagram_gml_visual_l11_level1.png", w: 4.6, h: 6.04, caption: "scr_spawn_enemies, scr_start_game, obj_gamemanager and obj_bullet - the block-for-block equivalent of the Level 1 code." },
};
function buildHandout(data) {
  const children = [
    brand.crestParagraph(1.2, { after: 140 }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "Lesson 11: Wave After Wave", bold: true, size: 30, color: brand.NAVY })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: data.engine, size: 24, color: brand.NAVY2 })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 }, children: [new TextRun({ text: "VIDEO GAME CREATION", size: 16, bold: true, color: brand.GOLD_TEXT, characterSpacing: 20 })] }),
    p("This week: clearing a wave of enemies no longer means the game is over - it means the NEXT wave begins. Clear all 3, and that's when you really win.", { bold: true }),
    p("Open your own [YourName]Game project from Lesson 10 - don't start a new one.", { bold: true }),
    p("Tip: no new assets this week - waves reuse the spawn routine you already built in Lesson 10. This completes the Level 2 Complete milestone!", { italics: true, color: "555555" }),
    h2("Setup"),
    ...data.setup.map(s => numbered(s, 0, 0)),
    h2("Level 1 - Minimal (MVP)"),
    p("Clearing a wave's enemies spawns a fresh wave, up to 3 total. Clearing wave 3 triggers the real win. The current wave number is shown on screen.", { italics: true }),
    ...diagram(...ACTIVITY),
    ...data.level1.map(s => numbered(s, 0, 1)),
  ];
  if (data.level1Code) children.push(code(data.level1Code));
  if (data.altPath) {
    children.push(h2("Alternate Path: " + data.altPath.title));
    children.push(p(data.altPath.intro, { italics: true, color: "555555" }));
    children.push(...data.altPath.steps.map(s => numbered(s, 0, 2)));
    if (data.file === "GameMaker") children.push(...diagram(ENGINE_DIAGRAMS.GameMaker.file, ENGINE_DIAGRAMS.GameMaker.w, ENGINE_DIAGRAMS.GameMaker.h, ENGINE_DIAGRAMS.GameMaker.caption));
  }
  children.push(
    h2("Before You Test: Check Your Game State"),
    p("Remember Lesson 10: a restart must put ALL game state back. This week you added new state, so check it too:", { italics: true }),
    ...data.audit.map(s => numbered(s, 0, 3)),
    h2("Level 2 - Complete (Alpha/Beta)"),
    p("Wave transitions are seamless and correct every time - no double-spawns, no skipped waves, exactly 3 waves before the real win, and restarting always returns to wave 1. Nothing in the code needs to change for Level 2; it is about testing what you built.", { italics: true }),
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
      headers: { default: brand.pageHeader("Lesson 11 Handout - " + data.engine) },
      footers: { default: brand.pageFooter() },
      children,
    }]
  });
}

// Shared Level 3 wording (same behavior in every engine - Rule 1)
const L3_STALEMATE = "The Stalemate is back - and now it can freeze the game at any of the three waves. If you fixed it in Lesson 10, check that your fix still works with waves. If you didn't, this may be the week it gets annoying enough to deal with. Find the cause and fix it in the way you, the Designer, think best. (Test it: let some enemies escape, destroy the rest, in wave 1, wave 2 and wave 3.)";
const STALEMATE_TROUBLE = "A wave never ends after you let some enemies escape - no next wave, no win, no Game Over: that is the Stalemate from Lesson 10 (Level 3), not a typo in your code. Escaped enemies cost a life but never count toward clearing the wave.";

const handoutData = [
  // ------------------------------------------------------------------ SCRATCH
  {
    engine: "Scratch", file: "Scratch",
    setup: [
      "Open your [YourName]Game project from Lesson 10.",
      "Create two new variables, wave and total_waves (both \"for all sprites\"). Tick the checkbox next to wave so it shows on the stage during play.",
    ],
    level1: [
      "On GameManager, find your \"when I receive [start game]\" script. After \"set lives to 3\", add \"set wave to 1\" and \"set total_waves to 3\". Add \"broadcast [spawn enemies]\" as the very last block, after \"set game_active to true\". GameManager now ASKS for enemies instead of the Enemy sprite making them on its own.",
      "On the Enemy sprite, find your spawn script (the one holding repeat 5: create clone of myself). Change its hat block from \"when I receive [start game]\" to \"when I receive [spawn enemies]\". Leave the separate \"when I receive [start game]\" / \"delete this clone\" script exactly as it is, so a restart still clears the old clones.",
      "On GameManager's \"when I receive [enemy hit]\" script, revise the win check (code below): inside \"if enemies_remaining = 0 then\", add an if/else. If wave = total_waves, win as before. Otherwise, change wave by 1, set enemies_remaining to 5 and broadcast [spawn enemies] again.",
      "Click the stage and play through. Clearing wave 1 or 2 should bring a fresh set of five instead of ending the game, and the wave number on stage should go up. Clearing wave 3 should show \"You Win!\".",
      "Keep your sounds: if you added the win, life-lost or game-over sounds in Lessons 6 and 8 (Level 3), they stay. The code below shows them as plain lines, in the scripts where you put them. If you skipped that goal, ignore those lines.",
    ],
    level1Code: L(`
// GameManager (hidden sprite):
when I receive [start game]
set score to 0
set lives to 3
@@ set wave to 1
@@ set total_waves to 3
set enemies_remaining to 5
set game_active to true
@@ broadcast [spawn enemies]

when I receive [enemy hit]
change enemies_remaining by -1
change score by 10
if enemies_remaining = 0 then
@@     if wave = total_waves then
        set game_active to false
        broadcast [you win]
@@     else
@@         change wave by 1
@@         set enemies_remaining to 5
@@         broadcast [spawn enemies]

// Enemy sprite (only the hat block changes):
@@ when I receive [spawn enemies]
repeat 5
    create clone of myself
    // (your existing position and wait blocks stay here)

// Enemy sprite (unchanged - still clears old clones on a restart):
when I receive [start game]
delete this clone
`),
    audit: [
      "wave and total_waves: confirm \"when I receive [start game]\" sets wave back to 1 (and total_waves to 3), so a restart always begins at wave 1.",
      "Anything extra you added for waves (a message, an effect, a sound): make sure \"when I receive [start game]\" puts it back too.",
    ],
    level2: [
      "Play a full 3-wave game: confirm waves 1 and 2 each spawn a fresh set of five with no win message, and only wave 3 triggers \"You Win!\".",
      "Let all 3 lives run out partway through wave 2 and confirm \"Game Over\" still appears, not a wave transition.",
      "Press R after a win or a loss and confirm wave is back to 1, along with score and lives, with exactly five enemies on screen.",
    ],
    level3: [
      L3_STALEMATE,
      "Visual: briefly announce each new wave, for example \"say [Wave 2!] for 1 seconds\" on the Player sprite when it hears [spawn enemies] for a wave 2 or later.",
      "Structure: notice [spawn enemies] is now broadcast from two places (the end of \"start game\" and the else branch of the win check), but the enemy-creating blocks exist only once.",
    ],
    trouble: [
      "Wave 1 immediately shows \"You Win!\": the if/else must compare wave = total_waves. Without that check, any cleared wave looks like a full win.",
      "New waves never spawn: confirm \"broadcast [spawn enemies]\" is inside the else branch, and that the Enemy sprite's spawn script starts with \"when I receive [spawn enemies]\" (spelled exactly the same as the broadcast).",
      "Ten enemies instead of five: the Enemy sprite still has a spawn script on \"when I receive [start game]\" as well as the new one. Only the \"delete this clone\" script belongs on [start game].",
      "Score or lives jump between waves: the else branch should only change wave and enemies_remaining, nothing else.",
      STALEMATE_TROUBLE,
    ],
    resource: "Student Resource List > Scratch section, or scratch.mit.edu/ideas",
  },

  // ------------------------------------------------------------------ GODOT
  {
    engine: "Godot Engine", file: "Godot",
    setup: [
      "Open your [YourName]Game project from Lesson 10.",
      "In your main scene, add a Label node (Godot's text-display node) and rename it WaveText. Place it near ScoreText and LivesText so all three are easy to see.",
    ],
    level1: [
      "In GameManager's script, add var wave := 1 and var total_waves := 3 with the rest of the shared game state. GameManager owns every number the game shares.",
      "In update_hud(), add a line that sets WaveText's text from wave and total_waves.",
      "In start_game(), add wave = 1 alongside the other resets. Main's spawn_enemies() does not change at all this week - that is the payoff of Lesson 10.",
      "In on_enemy_destroyed(), revise the win check into an if/else (code below): if this was the last wave, win as before. Otherwise advance wave, reset enemies_remaining and ask Main to spawn again. Notice the call is deferred: a wave is cleared in the middle of a collision, and Godot will not let you add new physics objects to the scene while it is still processing collisions. call_deferred waits until it is safe, the same idea as last week.",
      "Run the scene and play through. Clearing wave 1 or 2 should bring a fresh set of five instead of ending the game. Clearing wave 3 should show WinText.",
      "Keep your sounds: if you added WinSound, LifeLostSound and GameOverSound in Lessons 6 and 8 (Level 3), they stay. The code below shows their play() lines as plain, unhighlighted lines. If you skipped that goal, leave those lines out - $WinSound and the others do not exist in your scene.",
    ],
    level1Code: L(`
# GameManager's script (the new and revised members):
var enemies_remaining := 5
var lives := 3
var score := 0
var game_active := true
@@ var wave := 1
@@ var total_waves := 3

func start_game():
    for old_enemy in get_tree().get_nodes_in_group("enemies"):
        old_enemy.queue_free()
    enemies_remaining = 5
    lives = 3
    score = 0
@@     wave = 1
    game_active = true
    get_node("../WinText").hide()
    get_node("../LoseText").hide()
    update_hud()
    get_parent().spawn_enemies()

func update_hud():
    get_node("../ScoreText").text = "Score: " + str(score)
    get_node("../LivesText").text = "Lives: " + str(lives)
@@     get_node("../WaveText").text = "Wave: " + str(wave) + " of " + str(total_waves)

func on_enemy_destroyed():
    enemies_remaining -= 1
    score += 10
    update_hud()
    if enemies_remaining <= 0:
@@         if wave >= total_waves:
            game_active = false
            get_node("../WinText").text = "You Win! Press R to Restart"
            get_node("../WinText").show()
            $WinSound.play()  # your Lesson 6 Level 3 sound
@@         else:
@@             wave += 1
@@             enemies_remaining = 5
@@             update_hud()
@@             get_parent().call_deferred("spawn_enemies")

# Main scene's script: spawn_enemies() is unchanged.
`),
    audit: [
      "wave: confirm start_game() sets wave = 1, so a restart always begins at wave 1.",
      "WaveText: it is updated by update_hud(), which start_game() already calls, so it resets itself. Anything extra you added for waves (a message, a Tween, a sound) needs its own reset inside start_game().",
    ],
    level2: [
      "Play a full 3-wave game: confirm waves 1 and 2 each spawn a fresh set of five with no win message, and only wave 3 shows WinText.",
      "Let all 3 lives run out partway through wave 2 and confirm LoseText still appears, not a wave transition.",
      "Press R after a win or a loss and confirm wave is back to 1, along with score and lives, with exactly five enemies on screen.",
    ],
    level3: [
      L3_STALEMATE,
      "Visual: briefly show a \"Wave 2!\" message when a new wave spawns, using its own new Label node named WaveAnnouncementText (not WaveText, your HUD counter, and not WinText or LoseText, which stay reserved for the end of the round). Untick Visible on it, show it when a new wave spawns, and hide it again in start_game().",
      "Structure: notice spawn_enemies() is now called from two places (start_game() and the else branch of on_enemy_destroyed()), but the enemy-creating code exists only once.",
    ],
    trouble: [
      "Wave 1 immediately shows WinText: confirm the if/else checks wave >= total_waves, and that the else branch is lined up with the inner if, not the outer one.",
      "New waves never spawn: confirm the call inside the else branch is spelled exactly like the function (spawn_enemies), including in the quotes.",
      "An error mentioning \"flushing queries\" in the Debugger: spawn_enemies() was called directly instead of with call_deferred.",
      "Old enemies pile up on restart: confirm enemy.tscn's root node is still in the \"enemies\" group (Lesson 10 setup).",
      STALEMATE_TROUBLE,
    ],
    resource: "Student Resource List > Godot section, or docs.godotengine.org",
  },

  // ------------------------------------------------------------------ UNITY
  {
    engine: "Unity", file: "Unity",
    setup: [
      "Open your [YourName]Game project from Lesson 10.",
      "GameObject > UI > Legacy > Text, rename it WaveText, and position it near ScoreText and LivesText.",
    ],
    level1: [
      "In HUD.cs, add a public Text waveText field and a line in Update() that sets it from GameManager.wave and GameManager.totalWaves (code below). Then select the HUD GameObject and drag WaveText onto its new Wave Text slot in the Inspector.",
      "In GameManager.cs, add public static int wave = 1, public static int totalWaves = 3 and public static bool nextWaveRequested = false (code below).",
      "In RegisterKill(), revise the win check into an if/else: if this was the last wave, win as before. Otherwise advance wave, reset enemiesRemaining and raise the nextWaveRequested flag. Why a flag? RegisterKill() is static, so it belongs to the GameManager class, not to the GameManager object in your scene, and it cannot reach the Spawner slot you filled in last week. The flag is a note-to-self: GameManager's own Update() (which belongs to the object, and CAN use the Spawner slot) sees the note and spawns the wave.",
      "In ResetGame(), add wave = 1 and nextWaveRequested = false to the resets.",
      "In GameManager's Update(), add a check for nextWaveRequested: clear the flag, then call spawner.SpawnEnemies() (code below). EnemySpawner.cs does not change at all this week.",
      "Press Play and play through. Clearing wave 1 or 2 should bring a fresh set of enemies instead of ending the game. Clearing wave 3 should show the win message.",
      "Keep your sounds: if you added winSound, lifeLostSound and gameOverSound in Lessons 6 and 8 (Level 3), they stay, along with the static instance and AudioClip fields they use. The code below shows their PlayClipAtPoint lines as plain, unhighlighted lines. If you skipped that goal, leave those lines out.",
    ],
    level1Code: L(`
// HUD.cs (complete):
using UnityEngine;
using UnityEngine.UI;

public class HUD : MonoBehaviour {
    public Text scoreText;
    public Text livesText;
@@     public Text waveText;

    void Update() {
        scoreText.text = "Score: " + GameManager.score;
        livesText.text = "Lives: " + GameManager.lives;
@@         waveText.text = "Wave: " + GameManager.wave + " of " + GameManager.totalWaves;
    }
}

// GameManager.cs (the new and revised members):
@@ public static int wave = 1;
@@ public static int totalWaves = 3;
@@ public static bool nextWaveRequested = false;

public static void RegisterKill() {
    enemiesRemaining--;
    score += 10;
    if (enemiesRemaining <= 0) {
@@         if (wave >= totalWaves) {
            hasWon = true;
            gameActive = false;
            AudioSource.PlayClipAtPoint(instance.winSound, Camera.main.transform.position);  // your Lesson 6 Level 3 sound
@@         } else {
@@             wave++;
@@             enemiesRemaining = 5;
@@             nextWaveRequested = true;
@@         }
    }
}

public void ResetGame() {
    spawner.ClearEnemies();
    score = 0;
    lives = 3;
@@     wave = 1;
    enemiesRemaining = 5;
    hasWon = false;
    hasLost = false;
@@     nextWaveRequested = false;
    gameActive = true;
    spawner.SpawnEnemies();
}

void Update() {
    if (!gameActive && Keyboard.current.rKey.wasPressedThisFrame) {
        ResetGame();
    }
@@     if (nextWaveRequested) {
@@         nextWaveRequested = false;
@@         spawner.SpawnEnemies();
@@     }
}

// EnemySpawner.cs: unchanged.
`),
    audit: [
      "wave and nextWaveRequested: confirm ResetGame() sets wave = 1 and nextWaveRequested = false. Static fields keep their values across restarts until you set them.",
      "WaveText: HUD.cs updates it every frame, so it resets itself. Anything extra you added for waves (a message, a timer, a sound) needs its own reset inside ResetGame().",
    ],
    level2: [
      "Play a full 3-wave game: confirm waves 1 and 2 each spawn a fresh set of enemies with no win message, and only wave 3 shows the win message.",
      "Let all 3 lives run out partway through wave 2 and confirm the lose message still appears, not a wave transition.",
      "Press R after a win or a loss and confirm wave is back to 1, along with score and lives, with exactly five enemies on screen.",
    ],
    level3: [
      L3_STALEMATE,
      "Visual: briefly flash a \"Wave 2!\" style message with its own GUI.Label and a short timer when a new wave spawns, separate from the win and lose labels.",
      "Structure: notice SpawnEnemies() is now called from three places (EnemySpawner's Start(), ResetGame() and the wave check in Update()), but the enemy-creating code exists only once.",
    ],
    trouble: [
      "Wave 1 immediately shows the win message: confirm the if/else checks wave >= totalWaves, and that the else is paired with that if.",
      "New waves never spawn: confirm GameManager's Update() has the nextWaveRequested check, and that RegisterKill()'s else branch sets nextWaveRequested = true.",
      "NullReferenceException on waveText: the Wave Text slot on the HUD GameObject is empty. Drag WaveText onto it.",
      "Restarting leaves wave at whatever it was: confirm ResetGame() sets wave = 1.",
      STALEMATE_TROUBLE,
    ],
    resource: "Student Resource List > Unity section, or learn.unity.com",
  },

  // ------------------------------------------------------------------ GAMEMAKER
  {
    engine: "GameMaker", file: "GameMaker",
    setup: [
      "Open your [YourName]Game project from Lesson 10.",
      "Create a new Script resource named scr_spawn_enemies. GameMaker lets you keep each reusable function in its own script, like scr_start_game from last week.",
    ],
    level1: [
      "In scr_spawn_enemies, write a function spawn_enemies() holding just the loop that creates the five obj_enemy instances. Move that loop out of start_game() (code below). Nothing else belongs in this function.",
      "In scr_start_game, replace the spawn loop inside start_game() with a call to spawn_enemies(), and add obj_gamemanager.wave = 1; to the resets.",
      "On obj_gamemanager's Create event, add wave = 1; and total_waves = 3; alongside your other shared game state.",
      "On obj_gamemanager's Draw GUI event, add a draw_text() call showing the current wave under Score and Lives.",
      "On obj_bullet's Collision event with obj_enemy, revise the win check into an if/else (code below): if this was the last wave, win as before. Otherwise advance wave, reset enemies_remaining and call spawn_enemies() again.",
      "Press F5 (Run) and play through. Clearing wave 1 or 2 should bring a fresh set of five instead of ending the game. Clearing wave 3 should show \"You Win!\".",
      "Keep your sounds: if you added sfx_win, sfx_lifelost and sfx_gameover in Lessons 6 and 8 (Level 3), they stay. The code below shows their audio_play_sound lines as plain, unhighlighted lines. In GML Visual, keep your Play Audio blocks where they already are. If you skipped that goal, leave those lines out.",
    ],
    level1Code: L(`
// scr_spawn_enemies (new Script resource):
@@ function spawn_enemies() {
@@     for (var enemy_count = 0; enemy_count < 5; enemy_count++) {
@@         instance_create_layer(80 + enemy_count * 96, 80, "Instances", obj_enemy);
@@     }
@@ }

// scr_start_game (revised - the spawn loop is gone):
function start_game() {
    with (obj_enemy) {
        instance_destroy();
    }
    obj_gamemanager.__dnd_score = 0;
    obj_gamemanager.__dnd_lives = 3;
@@     obj_gamemanager.wave = 1;
    obj_gamemanager.enemies_remaining = 5;
    obj_gamemanager.has_won = false;
    obj_gamemanager.has_lost = false;
    obj_gamemanager.game_active = true;
@@     spawn_enemies();
}

// obj_gamemanager's Create event:
enemies_remaining = 5;
has_won = false;
__dnd_lives = 3;
has_lost = false;
__dnd_score = 0;
game_active = true;
@@ wave = 1;
@@ total_waves = 3;

// obj_gamemanager's Draw GUI event:
draw_text(20, 20, "Score: " + string(__dnd_score));
draw_text(20, 50, "Lives: " + string(__dnd_lives));
@@ draw_text(20, 80, "Wave: " + string(wave) + " of " + string(total_waves));
if (has_won) {
    draw_text(400, 50, "You Win! Press R to Restart");
}
if (has_lost) {
    draw_text(400, 90, "Game Over - Press R to Restart");
}

// obj_bullet's Collision event with obj_enemy:
audio_play_sound(sfx_hit, 1, false);
obj_gamemanager.enemies_remaining -= 1;
obj_gamemanager.__dnd_score += 10;
if (obj_gamemanager.enemies_remaining <= 0) {
@@     if (obj_gamemanager.wave >= obj_gamemanager.total_waves) {
        obj_gamemanager.has_won = true;
        obj_gamemanager.game_active = false;
        audio_play_sound(sfx_win, 1, false);  // your Lesson 6 Level 3 sound
@@     } else {
@@         obj_gamemanager.wave += 1;
@@         obj_gamemanager.enemies_remaining = 5;
@@         spawn_enemies();
@@     }
}
instance_destroy(other);
instance_destroy(self);
`),
    altPath: {
      title: "GML Visual (no typing)",
      intro: "The same wave pattern works with drag-and-drop blocks. Every block that changes shared state needs its Target set to obj_gamemanager, exactly as in Lessons 8 to 10. The diagram below shows the finished stacks.",
      steps: [
        "Create a new Script resource named scr_spawn_enemies. Its top-level block is \"Declare a New Function\" with Name = spawn_enemies, and everything below goes INSIDE that function block. Open scr_start_game and drag your existing spawn-loop blocks (the Repeat 5 block holding Create Instance, with its enemy_count blocks) out of the start_game function and into the new one. Check the connectors: a loose block runs at game start, before any room exists, and fails with a \"layer does not exist\" error.",
        "Back in scr_start_game, inside the start_game function, add a \"Set Variable\" block after your existing Set blocks: Target obj_gamemanager, Variable wave, Value 1, Relative unchecked. Then, as the last block inside the function, add a \"Function Call\" block with Function = spawn_enemies (leave Target empty and Temp unchecked). Use Function Call, not Execute Script, which does not create any enemies.",
        "On obj_gamemanager's Create event, add two \"Set Variable\" blocks (no Target needed, they run on obj_gamemanager itself): wave = 1 and total_waves = 3.",
        "On obj_gamemanager's Draw GUI event, below your Score and Lives blocks, add a \"Draw Value\" block (Drawing category): Caption \"Wave: \", Value wave, X 20, Y 80.",
        "On obj_bullet's Collision event with obj_enemy, find your existing \"If Variable\" block that checks enemies_remaining (Target obj_gamemanager, less than or equal to 0). Inside it, add a second \"If Variable\" block: Target obj_gamemanager, Variable wave, operation greater than or equal to, Value obj_gamemanager.total_waves. Put your existing win blocks (Set Variable has_won = true and Set Variable game_active = false, both Target obj_gamemanager) inside this second block.",
        "Directly after that second If Variable block add an \"Else\" block (Control category). Inside the Else: a \"Set Variable\" block (Target obj_gamemanager, Variable wave, Value 1, Relative checked); a \"Set Variable\" block (Target obj_gamemanager, Variable enemies_remaining, Value 5, Relative unchecked); and a \"Function Call\" block with Function = spawn_enemies.",
      ],
    },
    audit: [
      "wave: confirm start_game() sets obj_gamemanager.wave = 1, so a restart always begins at wave 1. (In Visual, that is the new Set Variable block inside the start_game function.)",
      "The Wave line is drawn from wave every frame, so it resets itself. Anything extra you added for waves (a message, a timer, an effect) needs its own reset inside start_game().",
    ],
    level2: [
      "Play a full 3-wave game: confirm waves 1 and 2 each spawn a fresh set of five with no win message, and only wave 3 shows \"You Win!\".",
      "Let all 3 lives run out partway through wave 2 and confirm \"Game Over\" still appears, not a wave transition.",
      "Press R after a win or a loss and confirm wave is back to 1, along with score and lives, with exactly five enemies on screen.",
    ],
    level3: [
      L3_STALEMATE,
      "Visual: briefly flash a \"Wave 2!\" message in Draw GUI using a short-lived timer variable, separate from the has_won and has_lost text.",
      "Structure: notice spawn_enemies() is now called from two places (start_game() and the else branch of the bullet's win check), but the enemy-creating loop exists only once.",
    ],
    trouble: [
      "Wave 1 immediately shows \"You Win!\": confirm the if/else compares wave >= total_waves, and that the Else belongs to that inner If, not the outer one.",
      "New waves never spawn: confirm the else branch calls spawn_enemies(). In Visual, that must be a Function Call block, not Execute Script.",
      "\"Layer does not exist\" error at game start (Visual): the spawn-loop blocks are loose in scr_spawn_enemies instead of nested inside the Declare a New Function block.",
      "Restarting leaves wave at whatever it was: confirm start_game() sets obj_gamemanager.wave = 1.",
      STALEMATE_TROUBLE,
    ],
    resource: "Student Resource List > GameMaker section, or gamemaker.io/en/tutorials",
  },
];

// =========================================================================
// TEACHER'S KEYS
// =========================================================================
function buildKey(data) {
  const children = [
    brand.crestParagraph(1.2, { after: 140 }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "Lesson 11 Teacher's Key: Wave After Wave", bold: true, size: 30, color: brand.NAVY })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: data.engine + " - Instructor Reference Only", size: 24, color: brand.NAVY2 })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 }, children: [new TextRun({ text: "VIDEO GAME CREATION", size: 16, bold: true, color: brand.GOLD_TEXT, characterSpacing: 20 })] }),
    h2("What This Lesson Teaches"),
    p(data.teaches),
    h2("Level 1 - Full Worked Solution"),
    ...data.level1.map(s => bullet(s)),
  ];
  if (data.level1Code) children.push(code(data.level1Code));
  children.push(...diagram(...ACTIVITY));
  if (ENGINE_DIAGRAMS[data.file]) children.push(...diagram(ENGINE_DIAGRAMS[data.file].file, ENGINE_DIAGRAMS[data.file].w, ENGINE_DIAGRAMS[data.file].h, ENGINE_DIAGRAMS[data.file].caption + " (the Visual path)"));
  children.push(
    h2("Why This Structure"),
    ...data.why.map(s => bullet(s)),
    h2("Level 2 / Level 3 Talking Points"),
    ...data.talkingPoints.map(s => bullet(s)),
    p("Level 2 - complete code:", { bold: true }),
    code(data.level2Code),
    p("Level 3 - complete code (additions on top of Level 1 highlighted):", { bold: true }),
    code(data.level3Code, "Highlighted lines are the Level 3 additions on top of the Level 1 code. Methods shown are the final versions of everything Level 3 touches."),
    h2("Common Student Mistakes"),
    ...data.mistakes.map(s => bullet(s)),
  );
  return new Document({
    numbering: numberingConfig,
    styles: stylesBlock,
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      headers: { default: brand.pageHeader("Lesson 11 Key - " + data.engine + " (Instructor Only)") },
      footers: { default: brand.pageFooter() },
      children,
    }]
  });
}

const STALEMATE_KEY = "The Stalemate (Level 3): do NOT hand over the fix. It was Lesson 10's Level 3 and is deliberately left in so it becomes irritating enough that students go back and fix it. Waves make it worse: after any escape, enemies_remaining can never reach 0, so that wave never ends - at any of the three waves. Confirm it is real if a student reports it, name it (the Stalemate), and nudge: 'what has to be true for a wave to be over?' The worked fix below makes an escape also resolve an enemy, and routes both the kill path and the escape path through ONE wave-cleared decision. Accept any design that guarantees every wave ends in exactly one outcome. Test: 3 kills and 2 escapes, 4 and 1, 0 and 5 (the last should be a loss only if lives run out), in each of the three waves.";

const keyData = [
  // ------------------------------------------------------------------ SCRATCH
  {
    engine: "Scratch", file: "Scratch",
    teaches: "Splitting a single-condition check (Lesson 6's 'are all enemies gone?') into a two-condition decision ('gone, AND was that the last wave?') - the first time this course asks students to nest a decision inside another decision - and reusing one 'make the enemies' routine from a new caller.",
    level1: [
      "The spawn script already exists from Lesson 10. This week only its hat block changes, from [start game] to [spawn enemies], which turns it into a reusable routine with two callers: the end of GameManager's start-game script, and the else branch of the win check.",
      "GameManager (Rule 13) owns wave and total_waves and makes every decision. The Enemy sprite still only reports and spawns what it is asked to.",
      "The delete-clones script stays on [start game]. Clones hear broadcasts, so on a restart every old clone deletes itself before GameManager's [spawn enemies] arrives.",
    ],
    why: [
      "Reusing the broadcast mechanism keeps this lesson consistent with everything Scratch has done since Lesson 6 - no new Scratch concept, just a new broadcast and a nested if.",
      "Naming the broadcast spawn enemies matches spawn_enemies in Godot and GameMaker and SpawnEnemies in Unity (Rule 12), so students in different engines can compare.",
      "Why the last-hit clone does not double-spawn: it broadcasts [enemy hit] and deletes itself in the same moment, so by the time GameManager broadcasts [spawn enemies] it is gone. Only the original Enemy sprite hears it as a spawner.",
    ],
    talkingPoints: [
      "Ask students to trace wave 2's clear out loud: enemies_remaining hits 0, wave (1) is compared with total_waves (3), they differ, so wave becomes 2, enemies_remaining resets to 5 and [spawn enemies] is broadcast again.",
      "For strong students: what would make each wave harder? (More enemies, faster movement.) That is explicitly Lesson 14's job, but the wave counter built today is exactly what difficulty scaling will key off.",
      STALEMATE_KEY,
    ],
    level2Code: L(`
// Level 2 is verification only - the Level 1 code is already correct, so no blocks change.
// Checks: (1) clear all five three times: waves 1 and 2 continue, wave 3 wins;
// (2) lose the last life in wave 2: Game Over, no new wave;
// (3) R after a win and after a loss: wave 1, score 0, lives 3, exactly five enemies.
`),
    level3Code: L(`
// GameManager - one home for the wave-cleared decision (Stalemate fixed):
when I receive [enemy hit]
change enemies_remaining by -1
change score by 10
if enemies_remaining = 0 then
@@     broadcast [wave cleared]

when I receive [enemy escaped]
change lives by -1
@@ change enemies_remaining by -1
if lives = 0 then
    set game_active to false
    broadcast [game over]
@@ else
@@     if enemies_remaining = 0 then
@@         broadcast [wave cleared]
    else
        start sound [sfx_lifelost]  // your Lesson 8 Level 3 sound

@@ when I receive [wave cleared]
@@ if wave = total_waves then
@@     set game_active to false
@@     broadcast [you win]
@@ else
@@     change wave by 1
@@     set enemies_remaining to 5
@@     broadcast [spawn enemies]

// Player sprite - wave announcement:
@@ when I receive [spawn enemies]
@@ if wave > 1 then
@@     say (join [Wave ] (wave)) for 1 seconds
`),
    mistakes: [
      "Game-state drift: wave not reset to 1 in the start-game script, so a restart after wave 3 begins at wave 3. Walk through the Handout's state check.",
      "Checking only enemies_remaining = 0 without the wave comparison, so clearing wave 1 immediately wins.",
      "Broadcasting [spawn enemies] outside the else branch, spawning an extra wave on the winning clear.",
      "Leaving a spawn script on [start game] as well as [spawn enemies]: ten enemies per wave.",
      "A student reports a wave that never ends: that is the Stalemate. Do not hand over the fix.",
    ],
  },

  // ------------------------------------------------------------------ GODOT
  {
    engine: "Godot Engine", file: "Godot",
    teaches: "Reusing an existing, named function (Main's spawn_enemies) from a new caller - and a first look at why an engine sometimes needs you to wait before changing the scene (call_deferred), now in the middle of a collision rather than at load time.",
    level1: [
      "Lesson 10 already extracted spawn_enemies() onto Main. This week it is called from a third place, the else branch of on_enemy_destroyed(), and its code does not change at all.",
      "wave and total_waves live on GameManager (Rule 13), alongside score and lives. update_hud() gets one line, and start_game() gets wave = 1.",
      "The new wave is requested with get_parent().call_deferred(\"spawn_enemies\"). A wave is cleared inside a collision callback, and Godot refuses to add collision objects to the scene while it is still flushing collision queries (the Debugger shows a 'flushing queries' error). Deferring the call waits until the end of the frame, the same idea as last week's start_game.call_deferred().",
    ],
    why: [
      "This mirrors Lesson 10's lesson exactly: one named routine, several callers. Now the caller is the game itself, not the player or the launch.",
      "The nested if/else keeps the win message reserved for the true end of the round: not every state change deserves the same visual weight.",
    ],
    talkingPoints: [
      "Ask students to name every place spawn_enemies() is called from (start_game() and the else branch) and what triggers each: the first load or R, and the game itself.",
      "For students comparing engines: Godot's call_deferred is a deliberate wait; Scratch's broadcast and Unity's flag-and-Update achieve the same 'ask now, do it at a safe moment' idea.",
      "Teacher check: the deferral in the else branch is a precaution against Godot's collision-flush restriction. If a student's enemies are spawned from a signal fired inside a physics callback and no error appears for them, the deferral is still harmless and correct.",
      STALEMATE_KEY,
    ],
    level2Code: L(`
# Level 2 is verification only - the Level 1 code is already correct, so no lines change.
# Checks: (1) clear all five three times: waves 1 and 2 continue, wave 3 shows WinText;
# (2) lose the last life in wave 2: LoseText, no new wave;
# (3) R after a win and after a loss: wave 1, score 0, lives 3, exactly five enemies.
`),
    level3Code: L(`
# Setup: add a NEW Label node named WaveAnnouncementText (separate from WaveText, the HUD counter) near the middle of the screen and untick Visible in the Inspector.
# GameManager's script - Level 3 (final versions of everything Level 3 touches):
func start_game():
    for old_enemy in get_tree().get_nodes_in_group("enemies"):
        old_enemy.queue_free()
    enemies_remaining = 5
    lives = 3
    score = 0
    wave = 1
    game_active = true
    get_node("../WinText").hide()
    get_node("../LoseText").hide()
@@     get_node("../WaveAnnouncementText").hide()
    update_hud()
    get_parent().spawn_enemies()

func on_enemy_destroyed():
    enemies_remaining -= 1
    score += 10
    update_hud()
    if enemies_remaining <= 0:
@@         wave_cleared()

func on_enemy_escaped():
    lives -= 1
@@     enemies_remaining -= 1
    update_hud()
    if lives <= 0:
        game_active = false
        get_node("../LoseText").text = "Game Over - Press R to Restart"
        get_node("../LoseText").show()
        $GameOverSound.play()  # your Lesson 8 Level 3 sound
@@     elif enemies_remaining <= 0:
@@         wave_cleared()
    else:
        $LifeLostSound.play()  # your Lesson 8 Level 3 sound

@@ func wave_cleared():
@@     if wave >= total_waves:
@@         game_active = false
@@         get_node("../WinText").text = "You Win! Press R to Restart"
@@         get_node("../WinText").show()
@@         $WinSound.play()  # your Lesson 6 Level 3 sound
@@     else:
@@         wave += 1
@@         enemies_remaining = 5
@@         update_hud()
@@         get_parent().call_deferred("spawn_enemies")
@@         announce_wave()

@@ func announce_wave():
@@     var banner = get_node("../WaveAnnouncementText")
@@     banner.text = "Wave " + str(wave) + "!"
@@     banner.show()
@@     await get_tree().create_timer(1.0).timeout
@@     banner.hide()
`),
    mistakes: [
      "Game-state drift: wave not reset to 1 in start_game(), so a restart after wave 3 begins at wave 3. Also a Level 3 announcement left visible after a restart.",
      "Calling spawn_enemies() directly in the else branch instead of deferring it: an error about flushing queries appears and no new wave spawns.",
      "Checking only enemies_remaining <= 0 without the wave comparison, so clearing wave 1 immediately wins.",
      "Spelling the deferred function name differently from the definition: call_deferred(\"spawn_enemies\") fails silently into the Output panel.",
      "A student reports a wave that never ends: that is the Stalemate. Do not hand over the fix.",
    ],
  },

  // ------------------------------------------------------------------ UNITY
  {
    engine: "Unity", file: "Unity",
    teaches: "Reusing EnemySpawner.SpawnEnemies() from a new caller, driven by gameplay itself - and a concrete, honest look at what static members cost: a static method cannot use an Inspector reference, so a wave request has to be passed through a flag.",
    level1: [
      "EnemySpawner is unchanged. SpawnEnemies() already has two callers (Start() and ResetGame()); GameManager's Update() becomes the third, when the wave check raises nextWaveRequested.",
      "wave, totalWaves and nextWaveRequested are static fields on GameManager, parallel to score and lives. HUD.cs reads wave and totalWaves every frame, the same poll-every-frame pattern as Lesson 9.",
      "The flag exists because RegisterKill() is static: it cannot use the Spawner slot (Inspector slots belong to one component instance). So it leaves a note and the instance Update() acts on it. This is the real cost of statics - the book edition revisits it (Book Notes: reconsider statics).",
    ],
    why: [
      "No singleton and no Find...(): the one reference is the Inspector slot from Lesson 10, the simplest and most familiar way to connect two objects.",
      "The flag is deliberately visible and named for what it does. It is a small, honest workaround that sets up the Semester 2 conversation about instance versus static state.",
    ],
    talkingPoints: [
      "Ask students to name every place SpawnEnemies() is now called from (EnemySpawner's Start(), ResetGame(), and GameManager's Update() on a wave request): three callers, one implementation.",
      "Why not call spawner.SpawnEnemies() straight from RegisterKill()? Let students try: the compiler complains about using an instance member from a static method. That is the lesson.",
      "For students comparing engines: Unity's flag-then-Update, Godot's call_deferred and Scratch's broadcast are three idioms for 'ask for a wave now, make it at a safe moment'.",
      STALEMATE_KEY,
    ],
    level2Code: L(`
// Level 2 is verification only - the Level 1 code is already correct, so no lines change.
// Checks: (1) clear all five three times: waves 1 and 2 continue, wave 3 shows the win message;
// (2) lose the last life in wave 2: lose message, no new wave;
// (3) R after a win and after a loss: wave 1, score 0, lives 3, exactly five enemies.
`),
    level3Code: L(`
// GameManager.cs - Level 3 (final versions of everything Level 3 touches):
@@ public static float waveMessageTimeLeft = 0f;

@@ static void WaveCleared() {
@@     if (wave >= totalWaves) {
@@         hasWon = true;
@@         gameActive = false;
@@         AudioSource.PlayClipAtPoint(instance.winSound, Camera.main.transform.position);  // your Lesson 6 Level 3 sound
@@     } else {
@@         wave++;
@@         enemiesRemaining = 5;
@@         nextWaveRequested = true;
@@     }
@@ }

public static void RegisterKill() {
    enemiesRemaining--;
    score += 10;
    if (enemiesRemaining <= 0) {
@@         WaveCleared();
    }
}

public static void RegisterEscape() {
    lives--;
@@     enemiesRemaining--;
    if (lives <= 0) {
        hasLost = true;
        gameActive = false;
        AudioSource.PlayClipAtPoint(instance.gameOverSound, Camera.main.transform.position);  // your Lesson 8 Level 3 sound
@@     } else if (enemiesRemaining <= 0) {
@@         WaveCleared();
    } else {
        AudioSource.PlayClipAtPoint(instance.lifeLostSound, Camera.main.transform.position);  // your Lesson 8 Level 3 sound
    }
}

public void ResetGame() {
    spawner.ClearEnemies();
    score = 0;
    lives = 3;
    wave = 1;
    enemiesRemaining = 5;
    hasWon = false;
    hasLost = false;
    nextWaveRequested = false;
@@     waveMessageTimeLeft = 0f;
    gameActive = true;
    spawner.SpawnEnemies();
}

void Update() {
    if (!gameActive && Keyboard.current.rKey.wasPressedThisFrame) {
        ResetGame();
    }
    if (nextWaveRequested) {
        nextWaveRequested = false;
        spawner.SpawnEnemies();
@@         waveMessageTimeLeft = 1f;
    }
@@     if (waveMessageTimeLeft > 0f) {
@@         waveMessageTimeLeft -= Time.deltaTime;
@@     }
}

void OnGUI() {
    // ...your existing You Win / Game Over labels stay exactly as they are...
@@     if (waveMessageTimeLeft > 0f) {
@@         GUI.Label(new Rect(350, 150, 300, 40), "Wave " + wave + "!");
@@     }
}
`),
    mistakes: [
      "Game-state drift: wave or nextWaveRequested not reset in ResetGame(), so a restart after wave 3 begins at wave 3, or fires a stray wave. Static fields keep their values.",
      "Forgetting to drag WaveText onto the HUD's Wave Text slot: NullReferenceException in HUD.Update().",
      "Trying to call spawner.SpawnEnemies() from RegisterKill(): a static method cannot use the instance Spawner slot.",
      "Checking only enemiesRemaining <= 0 without the wave comparison, so clearing wave 1 immediately wins.",
      "A student reports a wave that never ends: that is the Stalemate. Do not hand over the fix.",
    ],
  },

  // ------------------------------------------------------------------ GAMEMAKER
  {
    engine: "GameMaker", file: "GameMaker",
    teaches: "Giving the spawn loop its own named function (spawn_enemies) so start_game() and the win check can both call it - GameMaker's version of 'write it once, call it from more than one place'.",
    level1: [
      "In Lesson 10 the spawn loop lived inside start_game(). This week it moves into spawn_enemies() in its own Script resource, and start_game() calls it. The enemy-creating code still exists once.",
      "wave and total_waves live on obj_gamemanager (Rule 13), next to enemies_remaining. The bullet reaches them with the obj_gamemanager. prefix, exactly as it does for score.",
      "spawn_enemies() is a global function, so obj_bullet can call it with no prefix: the same call as start_game() makes.",
      "GML Visual path: the same three Function Call blocks and one Declare a New Function, with every Set Variable block's Target on obj_gamemanager. The wave check is a nested If Variable plus an Else (Rule 7 detail in the Handout and the diagram above).",
    ],
    why: [
      "Introducing a second Script resource is deliberate: it reinforces last week's idea that scripts hold reusable functions, and keeps start_game() short enough to read at a glance.",
      "Using the same names in Code and Visual (spawn_enemies, enemy_count, wave, total_waves) lets students compare the two paths side by side (Rules 11 and 12).",
    ],
    talkingPoints: [
      "Ask students to name every caller of spawn_enemies() (start_game() and the else branch of the bullet's win check) and what triggers each.",
      "Let students predict: what happens to wave if the bullet's else branch forgets obj_gamemanager.? (A variable-not-set error on the bullet, since wave lives on the manager.)",
      STALEMATE_KEY,
    ],
    level2Code: L(`
// Level 2 is verification only - the Level 1 code is already correct, so no lines change.
// Checks: (1) clear all five three times: waves 1 and 2 continue, wave 3 shows "You Win!";
// (2) lose the last life in wave 2: "Game Over", no new wave;
// (3) R after a win and after a loss: wave 1, score 0, lives 3, exactly five enemies.
`),
    level3Code: L(`
// scr_start_game - Level 3 (final versions of everything Level 3 touches):
function start_game() {
    with (obj_enemy) {
        instance_destroy();
    }
    obj_gamemanager.__dnd_score = 0;
    obj_gamemanager.__dnd_lives = 3;
    obj_gamemanager.wave = 1;
    obj_gamemanager.enemies_remaining = 5;
    obj_gamemanager.has_won = false;
    obj_gamemanager.has_lost = false;
@@     obj_gamemanager.wave_message_timer = 0;
    obj_gamemanager.game_active = true;
    spawn_enemies();
}

@@ function wave_cleared() {
@@     if (obj_gamemanager.wave >= obj_gamemanager.total_waves) {
@@         obj_gamemanager.has_won = true;
@@         obj_gamemanager.game_active = false;
@@         audio_play_sound(sfx_win, 1, false);  // your Lesson 6 Level 3 sound
@@     } else {
@@         obj_gamemanager.wave += 1;
@@         obj_gamemanager.enemies_remaining = 5;
@@         obj_gamemanager.wave_message_timer = game_get_speed(gamespeed_fps);
@@         spawn_enemies();
@@     }
@@ }

// obj_gamemanager's Create event (add):
@@ wave_message_timer = 0;

// obj_gamemanager's Step event:
if (!game_active && keyboard_check_pressed(ord("R"))) {
    start_game();
}
@@ if (wave_message_timer > 0) {
@@     wave_message_timer -= 1;
@@ }

// obj_gamemanager's Draw GUI event (add, after the existing lines):
@@ if (wave_message_timer > 0) {
@@     draw_text(400, 200, "Wave " + string(wave) + "!");
@@ }

// obj_bullet's Collision event with obj_enemy:
audio_play_sound(sfx_hit, 1, false);
obj_gamemanager.enemies_remaining -= 1;
obj_gamemanager.__dnd_score += 10;
if (obj_gamemanager.enemies_remaining <= 0) {
@@     wave_cleared();
}
instance_destroy(other);
instance_destroy(self);

// obj_enemy's Step event:
if (!obj_gamemanager.game_active) exit;
y += enemy_speed;
if (y > room_height) {
    obj_gamemanager.__dnd_lives -= 1;
@@     obj_gamemanager.enemies_remaining -= 1;
    if (obj_gamemanager.__dnd_lives <= 0) {
        obj_gamemanager.has_lost = true;
        obj_gamemanager.game_active = false;
        audio_play_sound(sfx_gameover, 1, false);  // your Lesson 8 Level 3 sound
@@     } else if (obj_gamemanager.enemies_remaining <= 0) {
@@         wave_cleared();
    } else {
        audio_play_sound(sfx_lifelost, 1, false);  // your Lesson 8 Level 3 sound
    }
    instance_destroy();
}

// GML Visual: put wave_cleared in a "Declare a New Function" block in scr_start_game holding the nested If Variable / Else stack from the bullet's Level 1 blocks; replace those blocks in obj_bullet's Collision event with a Function Call (Function = wave_cleared); in obj_enemy's escape branch add a Set Variable (Target obj_gamemanager, enemies_remaining, Value -1, Relative checked) after the Set Lives block, then an Else after the lives If with an If Variable (enemies_remaining <= 0) holding a Function Call (Function = wave_cleared). The announcement is a wave_message_timer Set Variable, a Step If Variable counting down, and an If Variable plus Draw Text in Draw GUI.
`),
    mistakes: [
      "Game-state drift: wave not reset to 1 in start_game(), so a restart after wave 3 begins at wave 3.",
      "Forgetting the obj_gamemanager. prefix on wave, total_waves and enemies_remaining inside obj_bullet.",
      "Visual: using Execute Script instead of Function Call for spawn_enemies, or leaving the spawn-loop blocks outside the Declare a New Function block (layer-does-not-exist error at game start).",
      "Checking only enemies_remaining <= 0 without the wave comparison, so clearing wave 1 immediately wins.",
      "A student reports a wave that never ends: that is the Stalemate. Do not hand over the fix.",
    ],
  },
];

// =========================================================================
// WRITE ALL FILES
// =========================================================================
handoutData.forEach(d => jobs.push([buildHandout(d), `Lesson_11_Handout_${d.file}.docx`]));
keyData.forEach(d => jobs.push([buildKey(d), `Lesson_11_Key_${d.file}.docx`]));
(async () => {
  for (const [doc, filename] of jobs) {
    const buf = await Packer.toBuffer(doc);
    fs.writeFileSync(filename, buf);
    console.log("wrote", filename);
  }
})();
