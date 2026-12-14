const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, LevelFormat, ExternalHyperlink,
  HeadingLevel, BorderStyle, WidthType, ShadingType, PageNumber, VerticalAlign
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
function warnBox(text) {
  return new Paragraph({
    spacing: { after: 200, before: 120 }, indent: { left: 180, right: 180 },
    shading: { fill: "FBEFD9", type: ShadingType.CLEAR },
    border: { left: { color: brand.GOLD, space: 8, style: "single", size: 18 } },
    children: [new TextRun({ text: "⚠ " + text, color: "6B4E10" })],
  });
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

// =========================================================================
// PREP CHECKLIST
// =========================================================================
{
  const doc = new Document({
    numbering: numberingConfig,
    styles: stylesBlock,
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      headers: { default: brand.pageHeader("Lesson 12 Prep Checklist") },
      footers: { default: brand.pageFooter() },
      children: [
        brand.crestParagraph(1.3, { after: 160 }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "Lesson 12 Teacher's Checklist / Prep Guide", bold: true, size: 32, color: brand.NAVY })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "Complete before class", size: 22, color: brand.NAVY2 })] }),
        new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 }, children: [new TextRun({ text: "VIDEO GAME CREATION", size: 16, bold: true, color: brand.GOLD_TEXT, characterSpacing: 20 })] }),

        h2("A New Phase Begins"),
        p("Lesson 11 reached Level 2 Complete - the mechanics are done. From here through Lesson 15, every lesson is about making that same loop feel good: sound this week, animation in Lesson 13, difficulty scaling in Lesson 14, and a final polish pass in Lesson 15. This is a lighter, more satisfying lesson than most - little new mechanical difficulty, mostly wiring up cues students can immediately hear."),

        h2("This Week: The Sound Payoff"),
        p("Since Lesson 2, several lessons have quietly offered an optional 'add a sound' Level 3 idea: a movement blip (Lesson 2), a shoot sound (Lesson 3), a hit/explosion sound (Lesson 4), and a victory sound (Lesson 6). Lesson 8 made life-lost and game-over sounds optional as well. Some students built these; many didn't. This week makes every one of those sounds mandatory for everyone - shoot, explosion, win, life-lost, game-over - plus one genuinely new sound (wave clear), matching the capstone's Level 3 feature list exactly. For students who already built the optional versions, today is mostly verification plus one new sound. For everyone else, this lesson gives full instructions as if starting fresh, the same self-contained approach every lesson uses."),
        checkbox("Read the Handout's Setup and Level 1 sections before class - for students who skipped the earlier optional sound ideas, this is effectively new material, not just a quick add-on."),

        h2("Self-Contained Lesson Assets"),
        p("One new sound effect is provided in this lesson's Assets folder: sfx_wave.wav (a short, upbeat wave-clear cue) - distinct from the existing sfx_shoot.wav, sfx_hit.wav, sfx_win.wav, sfx_lifelost.wav, and sfx_gameover.wav so all six are easy to tell apart by ear. The game-over sound reuses Lesson 8's existing sfx_gameover.wav asset rather than introducing a new one - no separate 'lose' sound exists in this course."),
        checkbox("Confirm sfx_wave.wav is present and playable before class (a quick double-click test on the demo laptop is enough)."),

        h2("Continuity From Lesson 11"),
        checkbox("Remind students to open their own [YourName]Game project from Lesson 11, not create a new one."),
        checkbox("If a student's Lesson 11 project is lost or broken, have a pre-built \"Lesson 11 complete\" starter available per engine (from the Lesson 11 Teacher's Keys) so they aren't blocked."),

        h2("Engine Verification"),
        checkbox("Confirm the demo laptop's Lesson 10-11 exercises (restart flow, multiple waves) still work for all 8 engines."),
        checkbox("Test a full round on every engine before class: a shot, a hit, an early wave clear, and a loss should each play a distinct, correctly-timed sound with no missing or doubled playback."),
        checkbox("Specifically test that the wave-clear sound and the win sound never both play on the same frame (the true-win branch and the wave-advance branch are mutually exclusive, but it's an easy mistake to place a sound call outside the if/else split)."),
        checkbox("001 Game Creator and Unreal (Windows demo laptop): confirm newly imported sfx_wave.wav is recognized correctly by each engine's audio import step."),

        h2("Materials"),
        checkbox("Print or queue digital copies of all 8 Student Handouts (or confirm students can access their engine's version electronically)."),
        checkbox("Have the 8 Teacher's Keys on hand (instructor reference only - do not distribute) in case a student needs a worked example beyond Level 1."),
        checkbox("Bring: demo laptop, projector cable/adapter, handout copies, and headphones or speakers for the demo (this is the first lesson where audio output actually matters for the lecture demo)."),

        h2("Known Gotchas This Week"),
        bullet("Students who already built an optional sound idea in an earlier lesson may assume today needs nothing from them - point out explicitly that today still adds one brand-new sound (wave clear) and makes the game-over/life-lost sounds mandatory if they skipped them."),
        bullet("The most likely mistake: placing a sound call outside the if/else split from Lesson 11, causing two round-ending sounds to play at once, or the wrong one to play."),
        bullet("A close second: forgetting that Scratch's \"start sound\" and most other engines' one-shot sound calls don't block gameplay - this is normal and expected, not a bug to fix."),
        bullet("Encourage a genuinely playful few minutes of testing this week - hearing a game respond to your actions is one of the most satisfying moments in the whole course, and it's worth letting students enjoy it."),
      ]
    }]
  });
  jobs.push([doc, "Lesson_12_Prep_Checklist.docx"]);
}

// =========================================================================
// STUDENT HANDOUTS
// =========================================================================
function buildHandout(data) {
  const children = [
    brand.crestParagraph(1.2, { after: 140 }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "Lesson 12: Hearing It Happen", bold: true, size: 30, color: brand.NAVY })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: data.engine, size: 24, color: brand.NAVY2 })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 }, children: [new TextRun({ text: "VIDEO GAME CREATION", size: 16, bold: true, color: brand.GOLD_TEXT, characterSpacing: 20 })] }),
    p("This week: your game finally sounds like a game. Four moments - firing, hitting, clearing a wave, and losing - each get their own distinct cue.", { bold: true }),
    p("Open your own [YourName]Game project from Lesson 11 - don't start a new one.", { bold: true }),
    p("If you already built an optional sound idea in an earlier lesson (Lessons 2, 3, 4, or 6), keep it - today reuses it directly instead of replacing it. If you didn't, today's steps are written as if starting fresh.", { italics: true, color: "555555" }),
    h2("Setup"),
    ...data.setup.map(s => numbered(s)),
    h2("Level 1 - Minimal (MVP)"),
    p("Four sounds fire at the correct moment, at least once each: a shot, a hit/explosion, a wave-clear (on any non-final wave), and a game over. No silence, no obviously wrong triggers.", { italics: true }),
    ...data.level1.map(s => numbered(s)),
  ];
  if (data.level1Code) children.push(code(data.level1Code));
  if (data.altPath) {
    children.push(h2("Alternate Path: " + data.altPath.title));
    children.push(p(data.altPath.intro, { italics: true, color: "555555" }));
    children.push(...data.altPath.steps.map(s => numbered(s)));
    if (data.altPath.code) children.push(code(data.altPath.code));
    if (data.altPath.note) children.push(p(data.altPath.note, { italics: true, color: "555555" }));
  }
  children.push(
    h2("Level 2 - Complete (Alpha/Beta)"),
    p("All four sounds fire reliably every time, with no missing or duplicate playback, and each is clearly distinguishable from the others by ear.", { italics: true }),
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
      headers: { default: brand.pageHeader("Lesson 12 Handout - " + data.engine) },
      footers: { default: brand.pageFooter() },
      children,
    }]
  });
}

const handoutData = [
  {
    engine: "Scratch", file: "Scratch",
    setup: [
      "Open your [YourName]Game project from Lesson 11.",
      "No new variables needed - today only adds sound blocks to code you already have.",
      "Confirm sfx_wave is uploaded to GameManager's Sounds tab (today's one genuinely new sound asset) and sfx_hit is uploaded to the Enemy sprite's (Scratch sound assets are scoped per-sprite, so upload each to whichever sprite's script will play it). If you skipped Lesson 8's optional sound idea, also upload sfx_gameover from the Lesson 8 Assets folder to the Player sprite - it becomes mandatory starting today.",
    ],
    level1: [
      "On the Player sprite's space-key script, confirm \"start sound [sfx_shoot]\" already fires next to \"create clone of [Bullet]\" - if it's missing (you may have skipped this as an optional idea back in Lesson 3), add it now.",
      "On the Enemy sprite's touching-Bullet branch, add \"start sound [sfx_hit]\" right before \"broadcast [enemy hit]\" - this plays once per hit, on the exact clone that was touched. Enemy never touches score or enemies_remaining itself (Rule 13) - that stays on GameManager.",
      "On GameManager's \"when I receive [enemy hit]\" script, add \"start sound [sfx_wave]\" to the else branch (the wave-advance case), right before \"broadcast [spawn enemies]\".",
      "On the Player sprite's \"when I receive [game over]\" script, confirm \"start sound [sfx_gameover]\" already fires (optional idea from Lesson 8) - add it now if it's missing, right before the \"say\" block. This sound is mandatory starting today even if you skipped it before.",
      "Click the stage and play through a full round - shooting, hitting, an early wave clear, and losing a life to zero should each sound distinct.",
    ],
    level1Code: [
      "Enemy sprite's touching-Bullet branch (revised):",
      "if <touching Bullet?> then",
      "  start sound [sfx_hit]",
      "  broadcast [enemy hit]",
      "delete this clone",
      "",
      "GameManager's \"when I receive [enemy hit]\" script (revised):",
      "change enemies_remaining by -1",
      "change score by 10",
      "if <enemies_remaining = 0> then",
      "  if <wave = total_waves> then",
      "    set game_active to 0",
      "    broadcast [you win]",
      "  else",
      "    change wave by 1",
      "    set enemies_remaining to 5",
      "@@     start sound [sfx_wave]",
      "    broadcast [spawn enemies]",
      "",
      "Player sprite's \"when I receive [game over]\" script (revised):",
      "start sound [sfx_gameover]        // your Lesson 8 Level 3 sound, mandatory as of today",
      "say [Game Over - Press R to Restart] for 3 seconds",
    ],
    level2: [
      "Play a full round: shoot, hit an enemy, clear wave 1 or 2, and separately let lives hit 0 - all four sounds should be clearly different from each other.",
      "If you built Lesson 6's optional victory sound, confirm it still plays on the true win (wave 3's clear) and doesn't also play the wave-clear sound on the same frame.",
      "Rapid shooting and a hit landing in the same instant should layer, not cut each other off - \"start sound\" doesn't block or loop, so this should already work correctly.",
    ],
    level3: [
      "Audio: if you haven't already, add Lesson 6's optional win sound now - \"start sound [sfx_win]\" right where \"broadcast [you win]\" fires on GameManager. It slots into the exact same branch as today's wave-clear sound, just the opposite outcome.",
      "Audio: design a second, alternate hit sound and randomly pick between the two each time (pick random 1 to 2), so repeated hits don't sound completely identical.",
      "Structure: notice all four sounds live in the exact spot representing their event - shoot with the shot, hit with the hit (on Enemy), wave/win with the branch that decides them (on GameManager), lose with the Player's own game-over script. None of them live in a generic \"forever\" script, and none of them require Enemy to know about score, wave, or lives.",
    ],
    trouble: [
      "No sound at all: confirm the correct sfx_ file was uploaded via the Sounds tab for the sprite the \"start sound\" block lives on - Scratch sound assets are scoped per-sprite, not shared automatically.",
      "Wave-clear and win sounds both play on wave 3: confirm \"start sound [sfx_wave]\" is only inside the else branch, not before the if/else splits.",
      "Game-over sound plays repeatedly, or doesn't play at all: confirm it lives on the Player's \"when I receive [game over]\" script (fires once per broadcast), not inside GameManager's per-frame checks.",
    ],
    resource: "Student Resource List > Scratch section, or scratch.mit.edu/ideas",
  },
  {
    engine: "Godot Engine", file: "Godot",
    setup: [
      "Open your [YourName]Game project from Lesson 11.",
      "Add a new AudioStreamPlayer2D node to GameManager, named WaveSound - today's one genuinely new sound, alongside the WinSound/LifeLostSound/GameOverSound nodes Lessons 6 and 8 already built (if you skipped those, add GameOverSound now too - it becomes mandatory starting today).",
      "Import sfx_wave.wav (Resources > Import > Sound) alongside your existing sfx_shoot.wav, sfx_hit.wav, and sfx_gameover.wav/sfx_lifelost.wav/sfx_win.wav.",
    ],
    level1: [
      "On the Player, confirm your AudioStreamPlayer2D.play() already fires in your fire function next to bullet instantiation (from Lesson 3) - add it now if it's missing.",
      "On the Enemy scene's script, confirm its own AudioStreamPlayer2D plays sfx_hit.wav when destroyed (from Lesson 4) - add it now if it's missing.",
      "Assign the new WaveSound node's Stream to sfx_wave.wav in the Inspector.",
      "In on_enemy_destroyed()'s nested if (from Lesson 11), add $WaveSound.play() to the wave-advance (else) branch.",
      "On GameManager, confirm $GameOverSound.play() already fires in on_enemy_escaped()'s lives-reaches-zero branch (from Lesson 8) - add the node and the line now if either is missing. This sound is mandatory starting today even if you skipped it before.",
      "Run the scene and play through a full round - shoot, hit, an early wave clear, and a loss should each sound distinct.",
    ],
    level1Code: [
      "func on_enemy_destroyed():",
      "    enemies_remaining -= 1",
      "    score += 10",
      "    update_hud()",
      "    if enemies_remaining <= 0:",
      "        if wave >= total_waves:",
      "            game_active = false",
      "            get_node(\"../WinText\").text = \"You Win! Press R to Restart\"",
      "            get_node(\"../WinText\").show()",
      "            $WinSound.play()  # your Lesson 6 Level 3 sound",
      "        else:",
      "            wave += 1",
      "            enemies_remaining = 5",
      "            update_hud()",
      "@@             $WaveSound.play()",
      "            get_parent().call_deferred(\"spawn_enemies\")",
      "",
      "func on_enemy_escaped():",
      "    lives -= 1",
      "    update_hud()",
      "    if lives <= 0:",
      "        game_active = false",
      "        get_node(\"../LoseText\").text = \"Game Over - Press R to Restart\"",
      "        get_node(\"../LoseText\").show()",
      "        $GameOverSound.play()  # your Lesson 8 Level 3 sound, mandatory as of today",
      "    else:",
      "        $LifeLostSound.play()  # your Lesson 8 Level 3 sound",
    ],
    level2: [
      "Play a full round: shoot, hit, an early wave clear, and a loss each produce a distinct sound.",
      "If you built the optional win sound, confirm it still plays on the true win, and WaveSound doesn't also fire on that same frame.",
      "Confirm $WaveSound, like $WinSound/$LifeLostSound/$GameOverSound, is its own dedicated node - no shared stream-swapping needed, since each node only ever plays its own one clip.",
    ],
    level3: [
      "Audio: if you haven't already, add the optional win sound now - it's the same $WinSound.play() pattern Lesson 6 built, alongside today's WaveSound.",
      "Audio: add slight pitch variation to hits by setting the Enemy's AudioStreamPlayer2D pitch_scale to a random value (e.g. randf_range(0.9, 1.1)) right before each .play() call.",
      "Structure: notice every round-ending sound (WinSound, WaveSound, LifeLostSound, GameOverSound) is its own small, dedicated node living on GameManager, right next to the state change it represents - four simple nodes instead of one more complicated shared one.",
    ],
    trouble: [
      "No sound on wave-clear: confirm $WaveSound.play() is actually inside the else branch, not after the if/else.",
      "NullReferenceException-style \"Node not found\" on WaveSound: confirm the node is actually named WaveSound (case-sensitive) and is a direct child of GameManager.",
      "Game-over or life-lost sound plays repeatedly: confirm the lose branch is still guarded by \"if lives <= 0\" / \"else\" as a one-time check (from Lesson 8), not re-triggering every frame.",
    ],
    resource: "Student Resource List > Godot section, or docs.godotengine.org",
  },
  {
    engine: "Unity", file: "Unity",
    setup: [
      "Open your [YourName]Game project from Lesson 11.",
      "Import sfx_wave.wav - today's one genuinely new clip - alongside your existing sfx_shoot.wav, sfx_hit.wav, sfx_gameover.wav, sfx_lifelost.wav, and (if you built it) sfx_win.wav.",
    ],
    level1: [
      "In GameManager.cs, add a public AudioClip waveClip field, then drag sfx_wave.wav onto it in the Inspector, right next to the gameOverSound/lifeLostSound fields Lesson 8 already added.",
      "Confirm the Player's AudioSource already plays sfx_shoot.wav on fire (from Lesson 3) - add it now if it's missing.",
      "Confirm the Enemy prefab's AudioSource already plays sfx_hit.wav on destroy (from Lesson 4) - add it now if it's missing.",
      "In RegisterKill()'s nested if (from Lesson 11), add AudioSource.PlayClipAtPoint(instance.waveClip, Camera.main.transform.position) to the wave-advance (else) branch - the same pattern instance.winSound/gameOverSound/lifeLostSound already use.",
      "Confirm RegisterEscape()'s lives-reaches-zero branch already calls AudioSource.PlayClipAtPoint(instance.gameOverSound, ...) (from Lesson 8) - add the field and the line now if either is missing. This sound is mandatory starting today even if you skipped it before.",
      "Press Play and play through a full round - shoot, hit, an early wave clear, and a loss should each sound distinct.",
    ],
    level1Code: [
      "public static void RegisterKill() {",
      "    enemiesRemaining--;",
      "    score += 10;",
      "    UpdateHUD();",
      "    if (enemiesRemaining <= 0) {",
      "        if (wave >= totalWaves) {",
      "            gameActive = false;",
      "            winText.text = \"You Win! Press R to Restart\";",
      "            winText.gameObject.SetActive(true);",
      "            AudioSource.PlayClipAtPoint(instance.winSound, Camera.main.transform.position); // your Lesson 6 Level 3 sound",
      "        } else {",
      "            wave++;",
      "            enemiesRemaining = 5;",
      "            UpdateHUD();",
      "@@             AudioSource.PlayClipAtPoint(instance.waveClip, Camera.main.transform.position);",
      "            nextWaveRequested = true;",
      "        }",
      "    }",
      "}",
      "",
      "public static void RegisterEscape() {",
      "    lives--;",
      "    UpdateHUD();",
      "    if (lives <= 0) {",
      "        gameActive = false;",
      "        loseText.text = \"Game Over - Press R to Restart\";",
      "        loseText.gameObject.SetActive(true);",
      "        AudioSource.PlayClipAtPoint(instance.gameOverSound, Camera.main.transform.position); // your Lesson 8 Level 3 sound, mandatory as of today",
      "    } else {",
      "        AudioSource.PlayClipAtPoint(instance.lifeLostSound, Camera.main.transform.position); // your Lesson 8 Level 3 sound",
      "    }",
      "}",
      "",
      "// In Update(): if (nextWaveRequested) { nextWaveRequested = false; spawner.SpawnEnemies(); }",
      "// (RegisterKill() is static and can't reach the instance-only spawner field directly - same flag trick from Lesson 11.)",
    ],
    level2: [
      "Play a full round: shoot, hit, an early wave clear, and a loss each produce a distinct sound.",
      "If you built the optional win sound, confirm it still plays on the true win, and waveClip doesn't also fire on that same frame.",
      "Confirm waveClip, like winSound/lifeLostSound/gameOverSound, is just one more Inspector-assigned AudioClip reached through instance - no new mechanism needed, same field-and-PlayClipAtPoint pattern as before.",
    ],
    level3: [
      "Audio: if you haven't already, add the optional win sound now - it's the same instance.winSound pattern Lesson 6 built, alongside today's waveClip.",
      "Audio: add slight pitch variation to hits by setting the Enemy's AudioSource.pitch to a random value (e.g. Random.Range(0.9f, 1.1f)) right before Play().",
      "Structure: notice every round-ending sound (winSound, waveClip, lifeLostSound, gameOverSound) is just one more Inspector-assigned AudioClip field on GameManager, reached the same way through instance - four simple fields instead of one more complicated shared AudioSource.",
    ],
    trouble: [
      "No sound on wave-clear: confirm the waveClip PlayClipAtPoint() call is actually inside the else branch, not after the if/else.",
      "NullReferenceException on instance.waveClip: confirm the AudioClip was actually dragged onto the Inspector field - the field existing in code isn't enough.",
      "Game-over or life-lost sound plays repeatedly: confirm the lose branch is still guarded by \"if (lives <= 0)\" / \"else\" as a one-time check (from Lesson 8), not re-triggering every frame.",
    ],
    resource: "Student Resource List > Unity section, or learn.unity.com",
    altPath: {
      title: "Visual Scripting",
      intro: "The same dedicated-per-event pattern works in a Script Graph instead of C#.",
      steps: [
        "On the win/wave Branch node from Lesson 11, add an Audio Play Clip One Shot node to each outcome, referencing the winClip/waveClip variables.",
        "On the escape graph, confirm an Audio Play Clip One Shot node already references the gameOverClip/lifeLostClip variables (from Lesson 8) in the matching branches - add them now if missing.",
      ],
    },
  },
  {
    engine: "GameMaker", file: "GameMaker",
    setup: [
      "Open your [YourName]Game project from Lesson 11.",
      "Create one new Sound resource: sfx_wave - today's one genuinely new sound. Keep sfx_win, sfx_lifelost, and sfx_gameover from Lessons 6 and 8 if you already have them.",
    ],
    level1: [
      "Confirm sfx_shoot already plays via audio_play_sound() in your shoot input code (Lesson 3) - add it now if it's missing.",
      "Confirm sfx_hit already plays via audio_play_sound() in obj_bullet's Collision event (Lesson 4/5) - add it now if it's missing, right after the score/enemies_remaining updates.",
      "In obj_bullet's Collision event's nested if (from Lesson 11), add audio_play_sound(sfx_wave, 1, false) to the wave-advance (else) branch.",
      "On obj_enemy's Step event, confirm audio_play_sound(sfx_gameover, 1, false) already fires inside the lives-reaches-zero branch (from Lesson 8) - add it now if it's missing. This sound is mandatory starting today even if you skipped it before.",
      "Press F5 (Run) and play through a full round - shoot, hit, an early wave clear, and a loss should each sound distinct.",
    ],
    level1Code: [
      "// obj_bullet's Collision event with obj_enemy (revised):",
      "audio_play_sound(sfx_hit, 1, false);",
      "obj_gamemanager.enemies_remaining -= 1;",
      "obj_gamemanager.__dnd_score += 10;",
      "if (obj_gamemanager.enemies_remaining <= 0) {",
      "    if (obj_gamemanager.wave >= obj_gamemanager.total_waves) {",
      "        obj_gamemanager.has_won = true;",
      "        obj_gamemanager.game_active = false;",
      "        audio_play_sound(sfx_win, 1, false); // your Lesson 6 Level 3 sound",
      "    } else {",
      "        obj_gamemanager.wave += 1;",
      "        obj_gamemanager.enemies_remaining = 5;",
      "@@         audio_play_sound(sfx_wave, 1, false);",
      "        spawn_enemies();",
      "    }",
      "}",
      "instance_destroy(other);",
      "instance_destroy(self);",
      "",
      "// obj_enemy's Step event (revised):",
      "if (!obj_gamemanager.game_active) exit;",
      "y += enemy_speed;",
      "if (y > room_height) {",
      "    obj_gamemanager.__dnd_lives -= 1;",
      "    if (obj_gamemanager.__dnd_lives <= 0) {",
      "        obj_gamemanager.has_lost = true;",
      "        obj_gamemanager.game_active = false;",
      "        audio_play_sound(sfx_gameover, 1, false); // your Lesson 8 Level 3 sound, mandatory as of today",
      "    } else {",
      "        audio_play_sound(sfx_lifelost, 1, false); // your Lesson 8 Level 3 sound",
      "    }",
      "    instance_destroy();",
      "}",
    ],
    level2: [
      "Play a full round: shoot, hit, an early wave clear, and a loss each produce a distinct sound.",
      "If you built the optional win sound, confirm it still plays on the true win, and sfx_wave doesn't also fire on that same frame.",
      "audio_play_sound() calls layer naturally - confirm rapid shooting and a hit landing together both play correctly, with no sound cutting another off.",
    ],
    level3: [
      "Audio: if you haven't already, add the optional win sound now - it's the same audio_play_sound(sfx_win, ...) pattern Lesson 6 built, alongside today's sfx_wave.",
      "Audio: add slight pitch variation to hits with audio_play_sound(sfx_hit, 1, false) followed by audio_sound_pitch(inst, random_range(0.9, 1.1)), where inst is the sound's returned instance handle.",
      "Structure: group all your Sound resources under one folder in the Asset Browser for organization, now that there are five of them.",
    ],
    trouble: [
      "No sound on wave-clear: confirm the sfx_wave call is actually inside the else branch, not after the if/else.",
      "Game-over or life-lost sound plays repeatedly: confirm the check is still guarded by \"if (obj_gamemanager.__dnd_lives <= 0)\" / \"else\" as a one-time check (from Lesson 8), not re-triggering every Step.",
      "Wrong instance's variables referenced: confirm the obj_gamemanager. prefix is present throughout the revised blocks, since this code still runs from obj_bullet and obj_enemy.",
    ],
    resource: "Student Resource List > GameMaker section, or manual.gamemaker.io",
    altPath: {
      title: "GML Visual (no typing)",
      intro: "The same sound calls work as drag-and-drop blocks instead of typed code.",
      steps: [
        "On obj_bullet's Collision event (GML Visual), add a \"Play Audio\" block (sfx_hit) right after your existing score/enemies_remaining Variable blocks.",
        "Add two more \"Play Audio\" blocks to the win-check's If Variable block from Lesson 11 - sfx_win on the True output, sfx_wave on the False output.",
        "On obj_enemy's escape branch, confirm a \"Play Audio\" block (sfx_gameover) already sits inside the lives-reaches-zero If Variable block, with sfx_lifelost on the Else (from Lesson 8) - add them now if missing.",
      ],
    },
  },
  {
    engine: "GDevelop", file: "GDevelop",
    setup: [
      "Open your [YourName]Game project from Lesson 11.",
      "No new resource-import step needed - GDevelop's \"Play a sound\" action references .wav files directly, the same as Lesson 3.",
    ],
    level1: [
      "Confirm the shoot event already has \"Action: Play a sound (sfx_shoot.wav)\" (Lesson 3) - add it now if it's missing.",
      "On the bullet-enemy collision event, add \"Action: Play a sound (sfx_hit.wav)\" alongside the existing Score/EnemiesRemaining actions.",
      "On the full-win event (Wave >= TotalWaves, from Lesson 11), add \"Action: Play a sound (sfx_win.wav)\" (only if you built it).",
      "On the advance-wave event (Wave < TotalWaves, from Lesson 11), add \"Action: Play a sound (sfx_wave.wav)\".",
      "Confirm the lose event (Lives <= 0, from Lesson 8) already has \"Action: Play a sound (sfx_gameover.wav)\" - add it now if it's missing. This sound is mandatory starting today even if you skipped it before.",
      "Click Preview and play through a full round - shoot, hit, an early wave clear, and a loss should each sound distinct.",
    ],
    level1Code: [
      "Bullet-Enemy collision event (revised):",
      "Condition: Bullet is in collision with Enemy",
      "Action: Score = Score + 10",
      "Action: EnemiesRemaining = EnemiesRemaining - 1",
      "Action: Play a sound (sfx_hit.wav)",
      "Action: Delete Bullet",
      "Action: Delete Enemy",
      "",
      "Full-win event (revised):",
      "Condition: EnemiesRemaining <= 0",
      "Condition: Wave >= TotalWaves",
      "Action: GameActive = 0",
      "Action: Show WinText",
      "Action: Play a sound (sfx_win.wav) // your Lesson 6 Level 3 sound",
      "",
      "Advance-wave event (revised):",
      "Condition: EnemiesRemaining <= 0",
      "Condition: Wave < TotalWaves",
      "Action: Wave = Wave + 1",
      "Action: EnemiesRemaining = 5",
      "@@ Action: Play a sound (sfx_wave.wav)",
      "Action: Repeat 5 times -> Create Enemy",
      "",
      "Escape-cleanup event (unchanged from Lesson 8):",
      "Condition: Enemy.Y() > 750",
      "Action: Lives = Lives - 1",
      "Action: Play a sound (sfx_lifelost.wav) // your Lesson 8 Level 3 sound",
      "Action: Delete Enemy",
      "",
      "Lose event (unchanged from Lesson 8):",
      "Condition: Lives <= 0",
      "Action: GameActive = 0",
      "Action: Show LoseText",
      "Action: Play a sound (sfx_gameover.wav) // your Lesson 8 Level 3 sound, mandatory as of today",
    ],
    level2: [
      "Play a full round: shoot, hit, an early wave clear, and a loss each produce a distinct sound.",
      "If you built the optional win sound, confirm it still plays on the true win, and sfx_wave.wav doesn't also fire on that same frame - the full-win and advance-wave events' Wave conditions should keep them mutually exclusive.",
      "\"Play a sound\" fires once per action - confirm rapid shooting and a hit landing together both play correctly, with no sound cutting another off.",
    ],
    level3: [
      "Audio: if you haven't already, add the optional win sound now - it slots into the exact same \"Play a sound\" action as today's wave sound, just a different event.",
      "Audio: add a Random object action to pick between two hit sound files each time, so repeated hits don't sound completely identical.",
      "Structure: for extra practice, try moving the repeated Play-a-sound actions into a Function (Project > Functions) that takes a filename parameter, callable from every event that needs one - not required, but a natural extension of Lesson 11's optional Functions idea.",
    ],
    trouble: [
      "No sound on wave-clear: confirm the advance-wave event's Play-a-sound action is present and its Wave < TotalWaves condition is correct.",
      "Both win and wave-clear sounds play together: confirm the two events' Wave conditions are exact opposites (>= vs. <), matching Lesson 11's original troubleshooting note.",
      "Game-over sound plays repeatedly: confirm the lose event's Lives <= 0 condition is a one-time trigger tied to GameActive, matching Lesson 8/10's pattern.",
    ],
    resource: "Student Resource List > GDevelop section, or wiki.gdevelop.io",
  },
  {
    engine: "TIC-80", file: "TIC-80",
    setup: [
      "Open your [YourName]Game project from Lesson 11.",
      "Design one new short SFX in the SFX Editor (F4): slot 6 (wave clear) - distinct from your existing slot 1 (shoot), slot 2 (hit), slot 3 (win, if built), slot 4 (life lost), and slot 5 (game over).",
    ],
    level1: [
      "Confirm sfx(1) already fires in your shoot branch (Lesson 3) - add it now if it's missing.",
      "In the bullets loop's hit branch, confirm sfx(2) already fires when a hit is detected (Lesson 4/5) - add it now if it's missing.",
      "In that same branch's nested if (from Lesson 11), add sfx(3) in the true-win case (only if you built it) and sfx(6) in the else (wave-advance) case.",
      "In the enemy movement loop's escape branch, confirm sfx(5) already fires inside the lives<=0 check (from Lesson 8) - add it now if it's missing. This sound is mandatory starting today even if you skipped it before.",
      "Press Esc, type run, press Enter, then play through a full round - shoot, hit, an early wave clear, and a loss should each sound distinct.",
    ],
    level1Code: [
      "-- bullets loop's hit branch (revised):",
      "score = score + 10",
      "enemies_remaining = enemies_remaining - 1",
      "sfx(2)",
      "if enemies_remaining <= 0 then",
      " if wave >= total_waves then",
      "  game_active = false",
      "  has_won = true",
      "  sfx(3) -- your Lesson 6 Level 3 sound",
      " else",
      "  wave = wave + 1",
      "  enemies_remaining = 5",
      "@@   sfx(6)",
      "  spawn_wave()",
      " end",
      "end",
      "",
      "-- enemy movement/escape loop (revised):",
      "for enemy_index=1,#enemies do",
      " local enemy=enemies[enemy_index]",
      " if enemy.alive then",
      "  enemy.ey=enemy.ey+0.3",
      "  if enemy.ey>136 then",
      "    enemy.alive=false",
      "    lives=lives-1",
      "    if lives<=0 then",
      "      game_active=false",
      "      has_lost=true",
      "      sfx(5) -- your Lesson 8 Level 3 sound, mandatory as of today",
      "    else",
      "      sfx(4) -- your Lesson 8 Level 3 sound",
      "    end",
      "  else",
      "    spr(3,enemy.ex,enemy.ey,0)",
      "  end",
      " end",
      "end",
    ],
    level2: [
      "Play a full round: shoot, hit, an early wave clear, and a loss each produce a distinct sound.",
      "If you built the optional win sound, confirm it still plays on the true win, and sfx(6) doesn't also fire on that same frame.",
      "None of today's sfx() calls need an sfx(-1) stop call or a replay-guard flag - each lives inside a branch that only executes once per actual hit or escape event, not a per-frame poll.",
    ],
    level3: [
      "Audio: if you haven't already, design slot 3 and add sfx(3) now - it slots into the exact same nested if as today's wave sound, just the opposite branch.",
      "Audio: design a second hit sound in an empty slot and alternate between the two using math.random(0,1), so repeated hits don't sound completely identical.",
      "Structure: label your six SFX Editor slots with a comment at the top of your code (e.g. -- slots: 1=shoot 2=hit 3=win 4=lifelost 5=gameover 6=wave) so the mapping stays clear as the project grows.",
    ],
    trouble: [
      "Wrong sound plays: confirm each sfx() call uses the slot number matching what you designed in the SFX Editor - it's easy to mix up adjacent slots.",
      "No sound on wave-clear: confirm sfx(6) is actually inside the else branch, not after the if/else.",
      "Game-over sound plays repeatedly: confirm the escape branch's lives<=0 check is still a one-time check (from Lesson 8), not re-triggering every frame.",
    ],
    resource: "Student Resource List > TIC-80 section, or github.com/nesbox/TIC-80/wiki",
  },
  {
    engine: "001 Game Creator (Windows only)", file: "001GameCreator",
    setup: [
      "Open your [YourName]Game project from Lesson 11.",
      "Import sfx_wave.wav (Resources > Import > Sound) - today's one genuinely new sound - alongside your existing sfx_shoot.wav, sfx_hit.wav, sfx_lifelost.wav, sfx_gameover.wav, and (if built) sfx_win.wav.",
    ],
    level1: [
      "Confirm your Spacebar Input Trigger already has Play Sound(sfx_shoot.wav) (Lesson 3) - add it now if it's missing.",
      "On the enemy Actor's \"Collided with actor\" Trigger, add Play Sound(sfx_hit.wav) as the first action, before the win-check nested If (from Lesson 11).",
      "In that same nested If, add Play Sound(sfx_win.wav) in the True branch (only if you built it) and Play Sound(sfx_wave.wav) in the Else branch.",
      "On the enemy Actor's \"Left/Entered Camera\" Trigger (from Lesson 8), confirm Play Sound(sfx_gameover.wav) already fires inside the lives<=0 branch - add it now if it's missing. This sound is mandatory starting today even if you skipped it before.",
      "Save, then Play/Test and play through a full round - shoot, hit, an early wave clear, and a loss should each sound distinct.",
    ],
    level1Code: [
      "enemy Actor Trigger: Collided with actor (revised) ->",
      "  If(game_active = 1)",
      "    Variable – Modify Value(score, Add, 10)",
      "    Variable – Modify Value(enemies_remaining, Subtract, 1)",
      "    Play Sound(sfx_hit.wav)",
      "    If(enemies_remaining <= 0)",
      "      If(wave >= total_waves)",
      "        Variable – Modify Value(game_active, Set, 0)",
      "        Play Sound(sfx_win.wav) // your Lesson 6 Level 3 sound",
      "        Message Box(\"You Win! - Press R to Restart\")",
      "      Else",
      "        Variable – Modify Value(wave, Add, 1)",
      "        Variable – Modify Value(enemies_remaining, Set, 5)",
      "@@         Play Sound(sfx_wave.wav)",
      "        Call Custom Event(SpawnWave)",
      "",
      "enemy Actor Trigger: Left/Entered Camera (unchanged from Lesson 8) ->",
      "  If(game_active = 1)",
      "    Variable – Modify Value(lives, Subtract, 1)",
      "    If(lives <= 0)",
      "      Variable – Modify Value(game_active, Set, 0)",
      "      Play Sound(sfx_gameover.wav) // your Lesson 8 Level 3 sound, mandatory as of today",
      "      Message Box(\"Game Over - Press R to Restart\")",
      "    Else",
      "      Play Sound(sfx_lifelost.wav) // your Lesson 8 Level 3 sound",
    ],
    level2: [
      "Play a full round: shoot, hit, an early wave clear, and a loss each produce a distinct sound.",
      "If you built the optional win sound, confirm it still plays on the true win, and sfx_wave.wav doesn't also fire on that same frame.",
      "Play Sound actions layer naturally - confirm rapid shooting and a hit landing together both play correctly, with no sound cutting another off.",
    ],
    level3: [
      "Audio: if you haven't already, add the optional win sound now - it slots into the exact same Play Sound action as today's wave sound, just a different branch.",
      "Audio: explore the Sound action's volume/pitch parameters (if available in your version) to add slight variation to the hit sound.",
      "Structure: notice Play Sound actions live directly inside the exact Trigger representing their event - no separate \"sound manager\" Actor is needed for a game this size.",
    ],
    trouble: [
      "No sound on wave-clear: confirm the Play Sound(sfx_wave.wav) action is actually inside the Else branch of the nested If, not before it.",
      "Game-over sound plays repeatedly: confirm the branch is still guarded by If(lives <= 0)/Else as a one-time check inside If(game_active = 1), matching Lesson 8's pattern.",
      "Imported sound doesn't play: confirm the file finished importing (check the Resources panel) before referencing it in a Play Sound action.",
    ],
    resource: "001gamecreator.com/wiki/, Student Resource List > 001 Game Creator",
  },
  {
    engine: "Unreal Engine (optional advanced track)", file: "Unreal",
    setup: [
      "Open your [YourName]Game project from Lesson 11.",
      "Import sfx_wave.wav as a Sound Wave asset - today's one genuinely new sound - alongside your existing sfx_shoot.wav, sfx_hit.wav, sfx_lifelost.wav, sfx_gameover.wav, and (if built) sfx_win.wav.",
    ],
    level1: [
      "Confirm your IA_Fire Enhanced Input Action Event already has a Play Sound 2D(sfx_shoot.wav) node chained after Spawn Actor from Class (Lesson 3) - add it now if it's missing.",
      "In your bullet-enemy collision handling, confirm Play Sound 2D(sfx_hit.wav) already fires after the successful Cast (Lesson 4) - add it now if it's missing, before the win-check.",
      "In HandleEnemyDestroyed's nested Branch (from Lesson 11), add Play Sound 2D(sfx_win.wav) in the True case (only if you built it) and Play Sound 2D(sfx_wave.wav) in the False case.",
      "In HandleEnemyEscaped, confirm Play Sound 2D(sfx_gameover.wav) already fires inside the Lives <= 0 Branch (from Lesson 8) - add it now if it's missing. This sound is mandatory starting today even if you skipped it before.",
      "Play in Editor and play through a full round - shoot, hit, an early wave clear, and a loss should each sound distinct.",
    ],
    level1Code: [
      "Custom Event HandleEnemyDestroyed (revised) ->",
      "  EnemiesRemaining = EnemiesRemaining - 1",
      "  Score = Score + 10",
      "  Play Sound 2D(sfx_hit.wav)",
      "  Call UpdateHUD(HUDWidget, Score, Lives, Wave)",
      "  Branch(EnemiesRemaining <= 0) -> True:",
      "    Branch(Wave >= TotalWaves) -> True:",
      "      GameActive = false",
      "      Play Sound 2D(sfx_win.wav) // your Lesson 6 Level 3 sound",
      "      Call SetStatus(HUDWidget, \"You Win! Press R to Restart\")",
      "    False:",
      "      Wave = Wave + 1",
      "      EnemiesRemaining = 5",
      "@@       Play Sound 2D(sfx_wave.wav)",
      "      Call UpdateHUD(HUDWidget, Score, Lives, Wave)",
      "      Call SpawnWave",
      "",
      "Custom Event HandleEnemyEscaped (unchanged from Lesson 8) ->",
      "  Lives = Lives - 1",
      "  Branch(Lives <= 0) -> True:",
      "    GameActive = false",
      "    Play Sound 2D(sfx_gameover.wav) // your Lesson 8 Level 3 sound, mandatory as of today",
      "    Call SetStatus(HUDWidget, \"Game Over - Press R to Restart\")",
      "  False:",
      "    Play Sound 2D(sfx_lifelost.wav) // your Lesson 8 Level 3 sound",
    ],
    level2: [
      "Play a full round: shoot, hit, an early wave clear, and a loss each produce a distinct sound.",
      "If you built the optional win sound, confirm it still plays on the true win, and sfx_wave.wav doesn't also fire on that same frame.",
      "Play Sound 2D nodes layer naturally - confirm rapid shooting and a hit landing together both play correctly.",
    ],
    level3: [
      "Audio: if you haven't already, add the optional win sound now - it slots into the exact same Play Sound 2D pattern as today's wave sound, just a different Branch case.",
      "Audio: use a Random Float in Range node to vary the Pitch Multiplier parameter on the hit sound's Play Sound 2D node for slight variety.",
      "Structure: notice every Play Sound 2D node this week lives directly inside the exact Custom Event representing its trigger - no separate audio-manager Blueprint needed for a game this size.",
    ],
    trouble: [
      "No sound on wave-clear: confirm the sfx_wave.wav Play Sound 2D node is actually wired inside the False case of the nested Branch, not before it.",
      "Game-over sound plays repeatedly: confirm the Branch is still a one-time check tied to GameActive, matching Lesson 8's pattern.",
      "No sound at all: confirm the imported asset is actually a Sound Wave (not left as a raw .wav in the Content Browser needing re-import).",
    ],
    resource: "dev.epicgames.com/community/learning, Student Resource List > Unreal",
    altPath: {
      title: "C++ (code, optional advanced track)",
      intro: "The same sound calls work in C++ instead of Blueprint nodes.",
      steps: [
        "Add UGameplayStatics::PlaySound2D(GetWorld(), HitSound) at the same spot as the Blueprint hit sound, and matching calls for WinSound/WaveSound inside your kill-handling function's nested if/else.",
        "Confirm UGameplayStatics::PlaySound2D(GetWorld(), GameOverSound) already fires inside your escape-handling function's lives<=0 branch (from Lesson 8), with LifeLostSound in the else case - add them now if either is missing.",
      ],
      note: "This mirrors the Blueprint path's Play Sound 2D nodes exactly - same moments, just called from code.",
    },
  },
];

handoutData.forEach(d => jobs.push([buildHandout(d), `Lesson_12_Handout_${d.file}.docx`]));

// =========================================================================
// TEACHER'S KEYS
// =========================================================================
function buildKey(data) {
  const children = [
    brand.crestParagraph(1.2, { after: 140 }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "Lesson 12 Teacher's Key: Hearing It Happen", bold: true, size: 30, color: brand.NAVY })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: data.engine + " - Instructor Reference Only", size: 24, color: brand.NAVY2 })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 }, children: [new TextRun({ text: "VIDEO GAME CREATION", size: 16, bold: true, color: brand.GOLD_TEXT, characterSpacing: 20 })] }),
    h2("What This Lesson Teaches"),
    p(data.teaches),
    h2("Level 1 - Full Worked Solution"),
    ...data.level1.map(s => bullet(s)),
  ];
  if (data.level1Code) children.push(code(data.level1Code));
  if (data.callout) children.push(warnBox(data.callout));
  children.push(
    h2("Why This Structure"),
    ...data.why.map(s => bullet(s)),
    h2("Level 2 / Level 3 Talking Points"),
    ...data.talkingPoints.map(s => bullet(s)),
    h2("Common Student Mistakes"),
    ...data.mistakes.map(s => bullet(s)),
  );
  return new Document({
    numbering: numberingConfig,
    styles: stylesBlock,
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      headers: { default: brand.pageHeader("Lesson 12 Key - " + data.engine + " (Instructor Only)") },
      footers: { default: brand.pageFooter() },
      children,
    }]
  });
}

const keyData = [
  {
    engine: "Scratch", file: "Scratch",
    teaches: "Formalizing earlier lessons' optional 'add a sound' ideas (Lessons 3, 4, 6, 8) into mandatory sounds, plus one genuinely new one (wave clear), each placed in the exact script Rule 13 already says owns that decision - no new Scratch concept, just recognizing where an event already happens and adding one block there.",
    level1: [
      "sfx_hit moves onto the Enemy sprite's own touching-Bullet branch, right where it already broadcasts [enemy hit] - Enemy still never touches score or enemies_remaining itself (Rule 13); it only reports that a hit happened.",
      "sfx_wave is the one genuinely new sound this week, added to GameManager's existing \"when I receive [enemy hit]\" script, in the else branch Lesson 11 already built.",
      "sfx_gameover (from Lesson 8's optional idea, not a new asset) becomes mandatory today and moves to the Player sprite's \"when I receive [game over]\" script, where Lesson 8 placed it - if a student already built it, nothing changes; if not, this is the one line of 'old' optional content this lesson actually requires.",
      "If a student built Lesson 6's optional sfx_win, it needs zero changes - it already lives in the correct (true-win) branch of the same nested if on GameManager.",
    ],
    why: [
      "Every sound this week lives inside a script that only runs once per actual event (a hit, a wave clear, a loss, a game over) - Scratch's clone-and-broadcast model has made every trigger point naturally one-shot since Lesson 5, so there's no risk of a sound replaying every frame.",
      "Keeping sfx_wave and sfx_win in opposite branches of the same if/else on GameManager (rather than, say, always playing sfx_wave and separately checking whether to also play sfx_win) guarantees they can never both fire on the same event - a direct benefit of Lesson 11's branching structure.",
      "sfx_hit staying on Enemy and sfx_wave/sfx_win staying on GameManager is the same Rule 13 split this project has kept since Lesson 6: Enemy reports, GameManager decides. There is no reason for this lesson's sounds to be the first thing that breaks that pattern.",
    ],
    talkingPoints: [
      "Ask students who already had sfx_shoot/sfx_hit/sfx_win/sfx_gameover from earlier optional lessons to identify, out loud, exactly which one sound is genuinely new to them today (sfx_wave) versus which one just became mandatory (sfx_gameover) - a good way to surface who's starting fresh versus who's just adding one line.",
      "For students ready for a stretch: ask what would happen if sfx_hit were moved from Enemy's touching-Bullet branch onto GameManager's \"when I receive [enemy hit]\" script instead - it would still work (both run once per hit), but Enemy's sprite would feel less 'alive' on its own. A good prompt for noticing that correctness and feel aren't always the same question.",
    ],
    mistakes: [
      "Placing sfx_wave or sfx_win before the if/else split on GameManager instead of inside their respective branches, causing both to play on every wave clear including the true win.",
      "Uploading a new sound file to the wrong sprite (Scratch sounds are per-sprite) and wondering why \"start sound\" doesn't find it.",
      "Forgetting that a student who skipped Lessons 3/4/6/8 entirely needs full instructions this week, not just 'add one sound' - this lesson's Handout is written to work for both cases.",
    ],
  },
  {
    engine: "Godot Engine", file: "Godot",
    teaches: "No new Godot mechanism this week - dedicated AudioStreamPlayer2D nodes were already established in Lessons 6 and 8 (WinSound, LifeLostSound, GameOverSound). This lesson adds one more node in the exact same style (WaveSound) and makes GameOverSound mandatory if it was skipped - purely a matter of recognizing which existing branches are the correct trigger points.",
    level1: [
      "WaveSound is the one genuinely new node this week - a dedicated AudioStreamPlayer2D living on GameManager, exactly like WinSound/LifeLostSound/GameOverSound before it.",
      "sfx_shoot and sfx_hit stay exactly where they were (Player's and Enemy's own AudioStreamPlayer2D nodes, from Lessons 3-4) - this lesson only touches GameManager's round-ending sounds.",
      "GameOverSound, optional since Lesson 8, becomes mandatory starting today - if a student skipped it, this is the lesson where it has to go in.",
    ],
    why: [
      "Keeping every round-ending sound on its own small, dedicated node (rather than one shared node swapping between clips) matches the project's established per-event pattern from Lessons 6 and 8, and keeps each node trivially simple - one node, one clip, one job.",
      "This is a direct continuation of Lesson 8's audio setup, not a new system - adding WaveSound is exactly the same two-step (add node, assign stream, call .play() at the right spot) students already did twice before.",
    ],
    talkingPoints: [
      "Ask students to name the four round-ending sounds now living on GameManager (WinSound, WaveSound, LifeLostSound, GameOverSound) and, for each, the exact one-time event that triggers it.",
      "For students comparing engines: Unity's parallel instance.waveClip via PlayClipAtPoint() this week is the same dedicated-per-event pattern, just reached through a static singleton instead of direct node references.",
    ],
    mistakes: [
      "Placing the $WaveSound.play() call outside the else branch, causing it to also fire on the true win.",
      "Node-not-found errors from a typo'd or misplaced WaveSound node name/path - it must be a direct child of GameManager, named exactly WaveSound.",
      "Skipping GameOverSound because it was optional before - it's mandatory as of this lesson.",
    ],
  },
  {
    engine: "Unity", file: "Unity",
    teaches: "No new Unity mechanism this week - GameManager.instance and AudioSource.PlayClipAtPoint() were already established in Lessons 6 and 8 (winSound, lifeLostSound, gameOverSound). This lesson adds one more Inspector-assigned AudioClip field (waveClip) in the exact same style and makes gameOverSound mandatory if it was skipped.",
    level1: [
      "waveClip is the one genuinely new field this week - an Inspector-assigned AudioClip on GameManager, reached through instance exactly like winSound/lifeLostSound/gameOverSound before it.",
      "sfx_shoot and sfx_hit stay exactly where they were (Player's and Enemy prefab's own AudioSource components, from Lessons 3-4) - this lesson only touches GameManager's round-ending sounds.",
      "gameOverSound, optional since Lesson 8, becomes mandatory starting today - if a student skipped it, this is the lesson where it has to go in.",
    ],
    why: [
      "Keeping every round-ending sound as its own small, Inspector-assigned AudioClip field (rather than one shared AudioSource swapping between clips) matches the project's established per-event pattern from Lessons 6 and 8, and keeps each addition trivially simple - one field, one clip, one PlayClipAtPoint() call.",
      "This is a direct continuation of Lesson 8's audio setup, not a new system - adding waveClip is exactly the same two-step (add field, assign clip, call PlayClipAtPoint() at the right spot) students already did twice before.",
    ],
    talkingPoints: [
      "Ask students to name the four round-ending sounds now living on GameManager (winSound, waveClip, lifeLostSound, gameOverSound) and, for each, the exact one-time event that triggers it.",
      "For students comparing engines: Godot's parallel $WaveSound.play() this week is the same dedicated-per-event pattern, just reached through direct node references instead of a static singleton.",
    ],
    mistakes: [
      "Placing the waveClip PlayClipAtPoint() call outside the else branch, causing it to also fire on the true win.",
      "Forgetting to drag the sfx_wave.wav asset onto GameManager's Inspector field after adding it in code - a common 'it compiles but plays nothing' mistake.",
      "Skipping gameOverSound because it was optional before - it's mandatory as of this lesson.",
    ],
  },
  {
    engine: "GameMaker", file: "GameMaker",
    teaches: "No new GameMaker mechanism this week - audio_play_sound() was already fully established by Lesson 3, so this lesson is purely about recognizing which existing branches (from Lessons 4, 8, 11) are the correct trigger points for one brand-new sound, and making an existing one mandatory.",
    level1: [
      "sfx_wave is the one genuinely new sound this week, placed exactly where Lesson 11's nested if already lives.",
      "sfx_gameover, optional since Lesson 8, becomes mandatory starting today - if a student skipped it, this is the lesson where it has to go in.",
      "audio_play_sound()'s three arguments (sound, priority, loop) stay identical to Lesson 3's original call - no new parameter usage needed.",
    ],
    why: [
      "Because every trigger point (a collision, a wave transition, an escape) is already event-driven rather than polled, today's sound doesn't need any kind of replay-guard - it fires from code that only runs once per actual occurrence.",
      "Keeping every sound call physically adjacent to the game-state change it represents (wave advance, then immediately the matching sound) keeps this lesson's addition easy to audit later - a direct continuation of the Structure principle from Lesson 7's original bugfix.",
    ],
    talkingPoints: [
      "Ask students to find all five audio_play_sound() calls now spread across obj_bullet and obj_enemy (sfx_hit, sfx_win, sfx_wave, sfx_gameover, sfx_lifelost) and name, for each, exactly which player action or game event causes it to run.",
      "For advanced students: ask what would need to change to give each enemy type (if the project ever added more than one) its own distinct hit sound - not required this week, a natural preview of expanding the Sound resource set later in the year.",
    ],
    mistakes: [
      "Placing the sfx_wave call outside the else branch, causing it to also fire on the true win.",
      "Forgetting the obj_gamemanager. prefix somewhere in the revised blocks, since this code still runs from obj_bullet and obj_enemy.",
      "Skipping sfx_gameover because it was optional before - it's mandatory as of this lesson.",
    ],
    callout: "Some students' projects may have already fixed the \"Stalemate\" bug from Lessons 10-11 (an optional Level 3 goal), which replaces obj_bullet's inline win/wave-advance if/else with a shared wave_cleared() function called from BOTH obj_bullet's hit path and obj_enemy's escape path. If a student's project already has wave_cleared(), the sfx_wave call belongs ONCE, inside wave_cleared()'s else branch - not duplicated inline in obj_bullet's Collision event the way the base Level 1 solution (see the Handout's code) shows it. Since this depends entirely on whether a student reached that optional Level 3 goal, check each project's actual structure before telling a student where to add the call.",
  },
  {
    engine: "GDevelop", file: "GDevelop",
    teaches: "No new GDevelop mechanism this week - the \"Play a sound\" action was already fully established by Lesson 3, so this lesson is purely about adding it to the correct existing events (from Lessons 4, 6, 8, 11), plus one brand-new event.",
    level1: [
      "sfx_hit.wav's Play-a-sound action joins the existing bullet-enemy collision event, alongside the Score and EnemiesRemaining actions already there.",
      "sfx_wave.wav is the one genuinely new sound this week, added to the advance-wave event Lesson 11 already built.",
      "sfx_gameover.wav, optional since Lesson 8, becomes mandatory starting today - if a student skipped it, this is the lesson where it has to go in.",
      "The full-win and advance-wave events' opposite Wave conditions (from Lesson 11) are exactly what keeps sfx_win.wav and sfx_wave.wav from ever firing together - no additional guard condition is needed this week.",
    ],
    why: [
      "GDevelop's action-per-event model means adding a sound is literally just one more Action row on an event that already exists - there's no separate 'wire this up to an event' step the way code-based engines need, which makes this an unusually low-friction lesson in this engine specifically.",
      "Keeping every sound action on the SAME event as the state change it corresponds to (rather than a separate audio-only event checking the same conditions again) avoids duplicating condition logic and keeps the project's event count from growing unnecessarily.",
    ],
    talkingPoints: [
      "Ask students to identify, for each Play-a-sound action (shoot, hit, win, wave, lifelost, gameover), which single event it lives on and why that's the correct event (not a nearby one that looks similar).",
      "For students ready for a stretch: revisit the Lesson 11 optional Functions idea and discuss what a reusable PlaySound(file) function would look like here, even though GDevelop's built-in action already makes it nearly as simple as calling one.",
    ],
    mistakes: [
      "Adding the sfx_wave.wav action to the wrong one of the two wave-related events (full-win vs. advance-wave), causing the wrong sound at the wrong moment.",
      "Forgetting that the full-win and advance-wave events need their opposite Wave conditions kept intact from Lesson 11 - editing one without checking the other can reopen the 'both fire at once' bug.",
      "Skipping sfx_gameover.wav because it was optional before - it's mandatory as of this lesson.",
    ],
  },
  {
    engine: "TIC-80", file: "TIC-80",
    teaches: "No new TIC-80 mechanism this week - sfx() was already fully established by Lesson 2, and the Lesson 8 slots (lifelost, gameover) already exist. This lesson adds one more slot (wave) in the exact same style and makes the gameover slot mandatory if it was skipped.",
    level1: [
      "sfx(6) (wave) is the one genuinely new sound this week, placed exactly where Lesson 11's nested if already lives.",
      "sfx(5) (gameover), optional since Lesson 8, becomes mandatory starting today - if a student skipped it, this is the lesson where it has to go in.",
      "sfx(2) (hit) stays exactly where it was (inside the bullets loop's hit branch) - this lesson only touches the wave-advance and escape branches.",
    ],
    why: [
      "TIC-80's collision detection scans every frame, but a hit only ever causes enemies_remaining to cross to a new value once - so code placed directly inside that specific crossing (not a separately-polled check in TIC() itself) is naturally edge-triggered, with no manual guard needed.",
      "Keeping every sound call physically adjacent to the game-state change it represents (wave advance, then immediately the matching sfx() call) keeps this lesson's addition easy to audit later.",
    ],
    talkingPoints: [
      "Ask students to name all six SFX Editor slots and their triggers from memory as a quick comprehension check before moving to lab time.",
      "For advanced students: ask what would need to change to give the hit sound slight pitch variation using math.random() - a natural preview of expanding beyond fixed sfx() calls later in the year.",
    ],
    mistakes: [
      "Placing sfx(6) outside the else branch, causing it to also fire on the true win.",
      "Mixing up slot numbers between adjacent slots - easy to do since they were designed close together in the SFX Editor.",
      "Skipping sfx(5) (gameover) because it was optional before - it's mandatory as of this lesson.",
    ],
  },
  {
    engine: "001 Game Creator (Windows only)", file: "001GameCreator",
    teaches: "No new 001 Game Creator mechanism this week - the Play Sound action was already fully established by Lesson 3, so this lesson is purely about adding it to the correct existing Triggers and branches (from Lessons 4, 7, 8, 11).",
    level1: [
      "Play Sound(sfx_hit.wav) joins the enemy Actor's \"Collided with actor\" Trigger, right after the score/enemies_remaining Variable updates that Lesson 7's bugfix already placed there.",
      "Play Sound(sfx_wave.wav) is the one genuinely new sound this week, placed exactly where Lesson 11's nested If already lives.",
      "Play Sound(sfx_gameover.wav), optional since Lesson 8, becomes mandatory starting today - if a student skipped it, this is the lesson where it has to go in.",
      "Every sound action this week sits inside the same If(game_active = 1) gate Lesson 10 introduced, so none of them can fire after the round has already ended.",
    ],
    why: [
      "Because Play Sound is a plain action with no special state, adding it anywhere in an existing Trigger's action list is safe and predictable - there's no separate registration step the way a code-based engine's AudioSource/AudioStreamPlayer needs.",
      "Keeping every sound action physically adjacent to the Variable change it represents continues the same Structure discipline this engine has followed since Lesson 7's bugfix - state changes (and now, sound) belong in the specific Trigger representing their event.",
    ],
    talkingPoints: [
      "Ask students to identify, for each Play Sound action (shoot, hit, win, wave, lifelost, gameover), which single Trigger it lives on and why that's the correct one.",
      "This is a good lesson to revisit the If(game_active = 1) gate from Lesson 10 one more time: point out that it protects sound the same way it protects score/lives - once the round ends, nothing inside that gate (including sound) can fire again until a restart.",
    ],
    mistakes: [
      "Placing Play Sound(sfx_wave.wav) outside the Else branch of the nested If, causing it to also fire on the true win.",
      "Adding a sound action outside the If(game_active = 1) gate, letting it keep firing after the round has already ended.",
      "Skipping Play Sound(sfx_gameover.wav) because it was optional before - it's mandatory as of this lesson.",
    ],
  },
  {
    engine: "Unreal Engine (optional advanced track)", file: "Unreal",
    teaches: "No new Blueprint mechanism this week - Play Sound 2D was already fully established by Lesson 3, so this lesson is purely about wiring it into the correct existing Custom Events and Branches (from Lessons 4, 8, 11).",
    level1: [
      "Play Sound 2D(sfx_hit.wav) joins HandleEnemyDestroyed right after the EnemiesRemaining/Score updates, before the nested Branch Lesson 11 built.",
      "Play Sound 2D(sfx_wave.wav) is the one genuinely new sound this week, wired into the False case of the nested Branch Lesson 11 already built.",
      "Play Sound 2D(sfx_gameover.wav), optional since Lesson 8, becomes mandatory starting today - if a student skipped it, this is the lesson where it has to go in.",
      "Every sound node this week is chained directly off the same Custom Event graph that already handles its corresponding state change - no separate audio Blueprint or Actor Component is needed for a game this size.",
    ],
    why: [
      "Chaining Play Sound 2D nodes directly into the existing HandleEnemyDestroyed/HandleEnemyEscaped graphs (rather than a separate audio-manager Blueprint) keeps this lesson's additions proportional to the game's actual complexity - the same restraint shown in Lessons 9 and 10 when building new UI/state systems only when genuinely needed.",
      "Placing sfx_win.wav and sfx_wave.wav in opposite cases of the same nested Branch (rather than an extra condition check) guarantees they can never both fire on the same event, for free, from Lesson 11's existing structure.",
    ],
    talkingPoints: [
      "Ask students to trace the full graph for a wave-3 clear: HandleEnemyDestroyed -> nested Branch True case -> GameActive = false, Play Sound 2D(sfx_win.wav), SetStatus - a good comprehension check tying this week's addition to last week's structure.",
      "For students on the C++ track: point out that UGameplayStatics::PlaySound2D() is the exact same function whether called from five different spots or wrapped in a small helper - a natural discussion of when extracting a helper function is worth it versus not, for a game this size.",
    ],
    mistakes: [
      "Wiring sfx_wave.wav's Play Sound 2D node outside the False case of the nested Branch, causing it to also fire on the true win.",
      "Forgetting to import a raw .wav as a proper Sound Wave asset before referencing it in a Play Sound 2D node.",
      "Skipping sfx_gameover.wav because it was optional before - it's mandatory as of this lesson.",
    ],
  },
];

keyData.forEach(d => jobs.push([buildKey(d), `Lesson_12_Key_${d.file}.docx`]));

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
