const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, ShadingType, Table, TableRow, TableCell, BorderStyle, WidthType, VerticalAlign, LevelFormat, TabStopType, LeaderType, HeightRule } = require("docx");
const brand = require("./brand.js");
const { buildFillableTestPlanPdf } = require("./fillable_test_plan_lib.js");

const CONTENT_WIDTH = 9360;

function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] }); }
function h1WithCheckbox(title, checkboxText) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    tabStops: [{ type: TabStopType.RIGHT, position: CONTENT_WIDTH }],
    children: [
      new TextRun(title),
      new TextRun({ text: "\t" + checkboxText, size: 20 }),
    ]
  });
}
function h2(text) { return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] }); }
function h3(text) { return new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(text)] }); }
function p(text, opts = {}) { return new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text, ...opts })] }); }
function bullet(text, level = 0) { return new Paragraph({ numbering: { reference: "bullets", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }

function cl(items) { return items.map(t => "☐ " + t); }

const border = { style: BorderStyle.SINGLE, size: 2, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };
function headerCell(text, width) {
  return new TableCell({ borders, width: { size: width, type: WidthType.DXA },
    shading: { fill: brand.NAVY2, type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 120, right: 120 },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ children: [new TextRun({ text, bold: true, color: "FFFFFF", size: 18 })] })] });
}
function textLinesCell(width, content, opts = {}) {
  const lines = Array.isArray(content) ? content : [content];
  return new TableCell({ borders, width: { size: width, type: WidthType.DXA },
    shading: { fill: opts.fill || "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 60, bottom: 60, left: 100, right: 100 },
    verticalAlign: VerticalAlign.TOP,
    children: lines.map((t, i) => new Paragraph({ spacing: { after: i === lines.length - 1 ? 0 : 40 }, children: [new TextRun({ text: t, size: 18 })] })) });
}

const FLAG_INFO = {
  IDE:   { label: "▶ IDE ONLY",     color: "1C4A86" },
  BUG:   { label: "↻ REGRESSION",   color: "B00020" },
  EYES:  { label: "◎ 2 TESTERS",    color: "2E7D32" },
  FAST:  { label: "◆ FAST",         color: "8A6D1E" },
};

function stepsCell(width, title, flags, stepsText, opts = {}) {
  const paras = [];
  paras.push(new Paragraph({ spacing: { after: flags.length ? 20 : 60 }, children: [new TextRun({ text: title, bold: true, size: 20, color: brand.NAVY })] }));
  if (flags.length) {
    const runs = [];
    flags.forEach((f, i) => {
      const info = FLAG_INFO[f];
      if (i > 0) runs.push(new TextRun({ text: "   ", size: 15 }));
      runs.push(new TextRun({ text: info.label, bold: true, size: 15, color: info.color }));
    });
    paras.push(new Paragraph({ spacing: { after: 60 }, children: runs }));
  }
  const stepLines = Array.isArray(stepsText) ? stepsText : [stepsText];
  stepLines.forEach((t, i) => paras.push(new Paragraph({ spacing: { after: i === stepLines.length - 1 ? 0 : 40 }, children: [new TextRun({ text: t, size: 18 })] })));
  return new TableCell({ borders, width: { size: width, type: WidthType.DXA },
    shading: { fill: opts.fill || "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 60, bottom: 60, left: 100, right: 100 },
    verticalAlign: VerticalAlign.TOP, children: paras });
}

function resultCell(width, opts = {}) {
  return new TableCell({ borders, width: { size: width, type: WidthType.DXA },
    shading: { fill: opts.fill || "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 60, bottom: 60, left: 100, right: 100 },
    verticalAlign: VerticalAlign.TOP,
    children: [
      new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "☐ Pass", size: 18 })] }),
      new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "☐ Fail", size: 18 })] }),
      new Paragraph({ children: [new TextRun({ text: "☐ N/A", size: 16, italics: true, color: "666666" })] }),
    ] });
}
function testTable(rows, startNum) {
  const headers = ["#", "Steps", "Expected Result (check off every item, then mark Pass/Fail/N/A)", "Result"];
  const widths  = [450, 3000, 4810, 1100];
  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: widths,
    rows: [
      new TableRow({ tableHeader: true, cantSplit: true, children: headers.map((t, i) => headerCell(t, widths[i])) }),
      ...rows.map((row, ri) => {
        const [title, flags, stepsText, expected] = row;
        const fill = ri % 2 ? "F3F6FA" : "FFFFFF";
        return new TableRow({
          cantSplit: true,
          children: [
            textLinesCell(widths[0], String(startNum + ri), { fill }),
            stepsCell(widths[1], title, flags, stepsText, { fill }),
            textLinesCell(widths[2], expected, { fill }),
            resultCell(widths[3], { fill }),
          ]
        });
      })
    ]
  });
}
function refTable(headers, widths, rows) {
  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: widths,
    rows: [
      new TableRow({ tableHeader: true, cantSplit: true, children: headers.map((t, i) => headerCell(t, widths[i])) }),
      ...rows.map((row, ri) => new TableRow({
        cantSplit: true,
        children: row.map((t, i) => textLinesCell(widths[i], t, { fill: ri % 2 ? "F3F6FA" : "FFFFFF" }))
      }))
    ]
  });
}

const numberingConfig = { config: [
  { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
  { reference: "numbers", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
]};

function commentsBox() {
  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [CONTENT_WIDTH],
    rows: [
      new TableRow({
        cantSplit: true,
        height: { value: 1500, rule: HeightRule.ATLEAST },
        children: [
          new TableCell({ borders, width: { size: CONTENT_WIDTH, type: WidthType.DXA },
            margins: { top: 80, bottom: 80, left: 100, right: 100 },
            verticalAlign: VerticalAlign.TOP,
            children: [new Paragraph({ children: [new TextRun({ text: "Tester Comments", bold: true, size: 18, color: brand.NAVY2 })] })] }),
        ]
      })
    ]
  });
}

let n = 1;
const fillableSections = [];
function section(title, intro, rows) {
  const t = testTable(rows, n);
  fillableSections.push({
    title,
    intro: Array.isArray(intro) ? intro.join(" ") : intro,
    rows: rows.map((row, ri) => {
      const [rtitle, flags, stepsText, expected] = row;
      return { num: n + ri, title: rtitle, flags, steps: stepsText, expected };
    }),
  });
  n += rows.length;
  const out = [h1WithCheckbox(title, "☐ All Pass      ☐ Had Failures")];
  if (intro) out.push(p(intro, { italics: true, color: "555555" }));
  out.push(t);
  out.push(new Paragraph({ spacing: { before: 120, after: 60 }, children: [] }));
  out.push(commentsBox());
  return out;
}

const children = [
  ...brand.titleBlock("Godot (GDScript) - Manual Play Test Plan", "Semester 1 Capstone - Code Complete Checklist"),
  p("This is a manual, play-by-hand test plan - no automated tests, just running the actual game and confirming each behavior. It mirrors the Unity Manual Play Test Plan's sections and numbering so the two stay easy to cross-reference, with every Editor-specific step translated to Godot's own windows and workflow."),
  p("Work through every section in order; a section near the bottom assumes everything above it already passes. If anything fails, fix it, rerun the game, and re-run that section (and anything after it that could plausibly be affected) before continuing."),
  p("This codebase was built with every lesson from the Unity engine's own First-Run Test Plan pass already applied (see each script's note in the Complete Codebase) - so this run is confirming those fixes actually hold in Godot too, not rediscovering them from scratch. Any Fail should still be logged in that section's Tester Comments box before moving on to fix it.", { bold: true }),
  p("This plan runs the same way whether you're testing from the Godot Editor's own Play button or a standalone exported build - it's one plan, not two. Some tests can only be performed from the Editor (anything that involves pausing and inspecting a node's live values in the Remote Scene Tree, for instance - an exported build has no Remote tab). Those are marked ▶ IDE ONLY below; if you're testing an export, check N/A for those instead.", { italics: true, color: "555555" }),

  h1("Godot Editor Windows You'll Need"),
  refTable(["Window", "If it's not already open/visible", "What you'll use it for"], [1700, 3260, 4400], [
    ["Scene dock", "Already open by default, usually top-left", "Lists every node in the currently open scene. Used while the game ISN'T running, to confirm field wiring."],
    ["Inspector", "Already open by default, usually right side - or click any node in the Scene dock", "Shows every exported field on whatever node is currently selected."],
    ["Remote tab", "Appears automatically as a tab next to \"Scene\" at the top of the Scene dock, but ONLY while the game is running (Play pressed)", "Shows the LIVE, currently-running scene tree instead of the editable one - this is how you inspect a node's CURRENT value (e.g. a Shield's remaining hits mid-game) rather than its starting value. Switch back to the \"Scene\" tab once you stop the game - the Remote tab disappears."],
    ["Output panel", "Window > Output, or it's usually already docked at the bottom", "Shows print() output and warnings."],
    ["Debugger panel", "Window > Debugger, or it's usually already docked at the bottom, next to Output", "Shows script errors (red) with a stack trace, and is where a breakpoint/pause stops execution if one is hit."],
    ["Play button", "Always visible - the ▶ icon at the top-right of the Editor window", "Runs the project's main scene. The adjacent Pause button freezes it in place without stopping it, similar to Unity's Pause."],
  ]),

  h1("Testing Techniques"),
  refTable(["Badge", "Meaning"], [2600, 6760], [
    ["▶ IDE ONLY", "Can only be performed from the Godot Editor - it needs the Remote tab, pausing, or another Editor-only window. Testing an exported build? Mark this one N/A instead of Pass/Fail."],
    ["↻ REGRESSION", "This test exists specifically to confirm something the Unity version needed a fix for actually holds here too (see the Complete Codebase's per-file notes) - or, for a Godot-specific item, to catch something that broke once in THIS engine's own first draft."],
    ["◎ 2 TESTERS", "Recommended, not required: a second person watching the game window while you trigger the test, especially for anything under a second."],
    ["⏱ FAST", "Happens quickly. Use the Remote-tab pause-and-inspect technique below, or temporarily slow a relevant exported value down in the Inspector."],
  ]),
  h3("Pausing and Inspecting (IDE only)"),
  p("While the game is running, click the Pause button next to Play. This freezes the running game in place - the game window stops updating, but the Remote tab (next to Scene, in the Scene dock) stays fully interactive and shows every node's CURRENT live values. Click any node in the Remote tab to inspect it. Click Pause again (or Play) to resume. If the Remote tab isn't visible, confirm the game is actually running - it only appears while Play is active.", { italics: true, color: "555555" }),
  h3("Slowing Things Down On Purpose"),
  p("Most of this project's numbers (speeds, intervals, cooldowns) are @export fields specifically so they can be tweaked without touching code. If a test is too fast to follow, pause, lower the relevant value on the live node in the Remote tab, and resume. Changes made to the Remote tab don't persist once you stop the game, so there's no cleanup needed afterward.", { italics: true, color: "555555" }),

  ...section("0. Prerequisites - Setup Checklist", "Confirm every one of these before testing anything else - a failure here causes confusing failures everywhere below for reasons that have nothing to do with the feature actually being tested. Every check in this section uses the Editor's own Scene dock/Inspector and has no exported-build equivalent - treat this whole section as ▶ IDE ONLY.", [
    ["No Script Errors in the Debugger", [], "Open the project and run it once (Play). Open the Debugger panel if it isn't already visible (Window > Debugger).",
      cl(["No red error messages appear in the Debugger", "No orphan-node warnings appear in the Output panel after stopping the game (a common sign something was instantiate()'d but never add_child()'ed, or queue_free()'d twice)"])],
    ["Core Scene Tree Nodes Present", [], "Open the Scene dock (the game should NOT be running - check the \"Scene\" tab, not \"Remote\"). Look down the tree.",
      cl(["GameManager is present and enabled", "EnemySpawner is present, with a child Timer named exactly BonusTimer", "Player is present and enabled, with Sprite2D, CollisionShape2D, FireAudio, and WalkingBeep all present underneath it", "HUD is present with ScoreLabel/LivesLabel/WaveLabel underneath it", "BannerLabel is present", "PowerUpSpawner is present and enabled", "FormationController is present and enabled", "At least one Shield node (e.g. Shield_1) is present and enabled"])],
    ["PackedScenes Exist", [], "Open the FileSystem dock and find your scenes folder.",
      cl(["An Enemy.tscn exists", "A Bullet.tscn exists", "An Explosion.tscn exists", "A PowerUp.tscn exists"])],
    ["GameManager Fields Assigned", [], "Select GameManager in the Scene dock and look at its Inspector. None of the fields below should say \"<empty>\".",
      cl(["Spawner is assigned", "Formation Controller is assigned", "Banner Label is assigned", "Sfx Player is assigned", "Life Lost Sound, Game Over Sound, Game Start Sound, Win Sound, and Wave Clip are all assigned"])],
    ["EnemySpawner Fields Assigned", [], "Select EnemySpawner in the Scene dock and look at its Inspector.",
      cl(["Enemy Scene is assigned"])],
    ["Enemy.tscn Inspector", [], "Open Enemy.tscn directly (double-click it in the FileSystem dock) and select its root node.",
      cl(["Explosion Scene is assigned", "Flash Texture is assigned (and is the WHITE/neutral sprite variant, not the baked-color one)", "The root Area2D has Monitoring and Monitorable both ON"])],
    ["Bullet.tscn Inspector", ["BUG"], "Open Bullet.tscn and select its root node.",
      cl(["Speed has a number in it (default 6)", "Hit Sound is assigned", "Monitoring and Monitorable both ON"])],
    ["Player Audio Source Count", [], "Select Player in the Scene dock and look at its children.",
      cl(["Exactly TWO separate AudioStreamPlayer nodes exist underneath it - FireAudio and WalkingBeep - not one shared between both"])],
    ["Player (Script) Fields", [], "Select Player and look at its Inspector.",
      cl(["Bullet Scene is assigned", "Fire Cooldown Max has a number in it (default 0.2)", "Bullet Y Offset has a number in it (default 0.7)", "Fire Audio is assigned to the FireAudio child, not WalkingBeep", "Walking Beep is assigned to the WalkingBeep child, not FireAudio", "Sprite Default, Sprite Left, Sprite Right, Sprite Up, and Sprite Down are all five assigned", "X Boundary and Y Boundary both have numbers in them (defaults 8 and 4.5)"])],
    ["HUD Fields Assigned", [], "Select HUD and look at its Inspector.",
      cl(["Score Label is assigned", "Lives Label is assigned", "Wave Label is assigned"])],
    ["Shield Fields (Each Shield)", [], "Select EACH Shield node one at a time and check its Inspector for all of the following, every time.",
      cl(["Hits Remaining has a number in it (default 3)", "Damage Colors array size is exactly ONE LESS than Hits Remaining, with that many colors filled in"])],
    ["PowerUp / PowerUpSpawner Fields", [], "Select PowerUpSpawner, then separately open PowerUp.tscn and select its root node.",
      cl(["PowerUpSpawner's Power Up Scene is assigned", "PowerUpSpawner's Min Interval and Max Interval both have numbers in them (defaults 8 and 15)", "PowerUp.tscn's Fall Speed has a number in it (default 1)"])],
    ["FormationController Fields", [], "Select FormationController and look at its Inspector.",
      cl(["Move Speed, Max Move Speed, Speed Ramp Per Edge, Step Down, and X Boundary all have numbers in them (defaults 4.5, 7, 1.2, 0.5, 8)", "X Boundary is not set below about 6.5"])],
    ["Input Map Actions Exist", ["BUG"], "Open Project > Project Settings > Input Map.",
      cl(["ui_select exists and is bound to Space (it's a built-in default - confirm it wasn't accidentally removed)", "restart exists and is bound to R (this one does NOT exist by default - it must have been added by hand)"])],
  ]),

  ...section("1. Title Screen & Start", "Covers the title-screen fade and the Space-key fire-guard.", [
    ["Title Screen Fades In, Centered", ["BUG"], "Press Play. Don't touch any other keys yet - just watch the game window.",
      cl(["Text reads \"Kestrel Watch\" and \"Press SPACE to begin your watch\"", "The text fades in gradually over about half a second - it does not pop in instantly", "That text is horizontally centered on the actual game window", "No enemies are visible anywhere on screen", "No sound is playing"])],
    ["Space Starts the Game", [], "Press the Space key to start.",
      cl(["The title text disappears", "A game-start sound plays exactly once", "Wave 1's enemies spawn on screen (5 of them)", "The Player does NOT also fire a bullet on that same Space press"])],
    ["R Does Nothing Before Game Starts", [], "Immediately after starting (within the first second or two), press the R key.",
      cl(["Nothing happens - R only works once the game has ended (Section 6 below)"])],
  ]),

  ...section("2. Core Movement & Shooting", "The baseline movement/firing mechanics.", [
    ["Movement, Boundaries, Sprite & Sound", [], "With the game running, hold each arrow key (Up, Down, Left, Right) one at a time for a couple of seconds, then release it.",
      cl(["The Player moves smoothly in the pressed direction", "The Player's sprite SWAPS to the matching directional sprite while moving - this is a texture swap, not a rotation/flip", "The Player stays within the play area and can reach every edge with no visible gap (see the Setup Guide's camera-calibration note if there's a gap)", "Releasing the key returns the Player to its default (idle) sprite", "A walking/beep sound loops continuously while moving and stops the instant you release the key", "The Player's sprite blinks on and off (visibly flickers) while moving"])],
    ["Firing Rhythm & Bullet Flash", ["FAST"], "Press (don't hold) the Space key once, watch what happens, then press it several more times in a row at a quick but deliberate pace. Separately, try HOLDING Space down continuously for a few seconds without releasing it.",
      cl(["Each individual press of Space fires exactly one bullet - one press, one bullet, every time", "Holding Space down does NOT cause continuous automatic fire - by design, a NEW press is required for every shot, even if the cooldown has already expired", "Pressing Space again before the short cooldown expires does nothing (no bullet, no sound) until the cooldown clears", "Each bullet travels upward and disappears once it goes off the top of the screen if it doesn't hit anything", "Each shot plays a sound", "Each bullet briefly flashes yellow and grows slightly larger right when it spawns, fading back to its normal look after roughly a tenth of a second"])],
    ["Hit Reaction & Explosion", ["FAST"], "Aim at an enemy and hit it with a bullet.",
      cl(["The enemy visibly flickers (flashes, then returns to normal)", "An explosion appears at the enemy's position and grows slightly larger before disappearing", "A hit sound plays", "Both the enemy and the bullet that hit it are gone shortly afterward"])],
  ]),

  ...section("3. Waves, Score, Lives", "The wave/score/lives systems, including the Godot port's cancellable-Timer fix for the bonus-enemy spawn.", [
    ["Wave 2 Clears & Escalates", [], "Destroy every enemy in Wave 1 by shooting them, without letting any reach the bottom of the screen.",
      cl(["A \"Wave 2!\" message flashes briefly on screen", "A wave-clear sound plays", "Wave 2's enemies spawn (6 of them) and march as a formation (see Section 7)", "The formation's side-to-side pace clearly reads as a real threat, and gets visibly quicker each time it steps down"])],
    ["Escape Still Counts Toward Wave Clear", [], "On a later wave, let at least one enemy reach the bottom of the screen without shooting it.",
      cl(["A life is lost (watch the Lives number in the HUD)", "A life-lost sound plays", "That enemy still counts toward clearing the wave"])],
    ["Mixed Clear Still Advances Wave", [], "Clear one full wave using a mix - shoot some enemies and let others reach the bottom.",
      cl(["The wave still advances once every enemy is accounted for, regardless of whether each was shot or escaped"])],
    ["HUD Updates Immediately", [], "Watch the HUD throughout a full wave - Score, Lives, and Wave, right after every kill, every escape, and every wave change.",
      cl(["Score updates immediately after every kill - no delay", "Lives updates immediately after every escape - no delay", "Wave updates immediately when a new wave starts - no delay"])],
    ["Game Over Fade & Centering", [], "Let all 3 lives run out.",
      cl(["\"Game Over - Press R to Restart\" fades in gradually over about half a second", "That text appears centered on the game window", "A game-over sound plays exactly once"])],
    ["Win Fade & Centering", [], "On a separate run, clear all 3 waves completely without losing all your lives.",
      cl(["\"You Win! Press R to Restart\" fades in the same gradual way", "That text appears centered on the game window", "A win sound plays exactly once"])],
  ]),

  ...section("4. Restart", "Confirms reset_game() actually returns the game to a true starting state.", [
    ["Restart Resets Core State", [], "After a win or loss screen is showing, press the R key.",
      cl(["Score resets to 0", "Lives resets to 3", "Wave resets to 1", "Wave 1's 5 enemies spawn fresh on screen"])],
    ["Restart Restores Shields", ["IDE"], [
        "Start a new run and let at least one Shield take a hit but survive, and let a SEPARATE Shield take enough hits to be fully destroyed (disappear). Pause the game and use the Remote tab to check each Shield's Hits Remaining matches what you'd expect, then resume.",
        "Lose or win that run and press R to restart. Pause again and check each Shield via the Remote tab.",
      ],
      cl(["Every Shield - including the one that was fully destroyed - is back to its starting Hits Remaining value", "Every Shield is back to its original color", "The Shield that had fully disappeared is visible and active again"])],
    ["Restart Resets Wave 2+ Formation Speed", ["IDE", "BUG"], "Reach Wave 2 and let the formation step down/escalate at least twice. Note roughly how fast it's moving. Then let the run end (win or lose) and press R. Reach Wave 2 again on the new run.",
      cl(["Wave 2's formation starts marching at its normal starting pace again on the new run - NOT still escalated from the previous run"])],
  ]),

  ...section("5. Level 3 Polish - Variety & Feel", "The full set of small polish features, built in together rather than as a pick-one-or-two option.", [
    ["Striped Row Coloring", [], "Watch a full wave of normal (non-gold/bonus) enemies spawn and descend.",
      cl(["Enemies visibly alternate between two shades of red/pink in a striped pattern by spawn order - not all one uniform color"])],
    ["Score Variety 5-15", [], "Destroy several normal enemies in a row and watch the Score number after each one.",
      cl(["Each kill awards a different point value somewhere between 5 and 15 - not always the exact same number"])],
    ["Per-Enemy Lane Speed Variation", [], "Watch several enemies descending in lane mode (an odd-numbered wave - Wave 1 or Wave 3) for a few seconds.",
      cl(["Enemies are visibly moving at slightly different speeds from each other - not in perfect lockstep"])],
    ["Title/Win/Lose Text Centered", ["BUG"], "Across one playthrough, look specifically at the title screen text, the win text, and the lose text.",
      cl(["Title text is horizontally centered", "Win text is horizontally centered", "Lose text is horizontally centered", "None of them sits off toward one edge of the screen"])],
  ]),

  ...section("6. Stretch Feature - Bonus Enemy", "Built in from the first draft with the Godot-specific cancellable-Timer fix already applied - see enemy_spawner.gd's note in the Complete Codebase.", [
    ["Gold Bonus Enemy Appears", [], "Reach Wave 2 (an even-numbered wave). The row spawns first; watch for one more enemy to join a beat later.",
      cl(["Exactly one extra enemy joins the wave a short moment (under a second) after the rest of the row, at the same row height", "That enemy is visibly gold-tinted, overriding the striped red/pink pattern from Section 5"])],
    ["Bonus Enemy Score & Speed", [], "Destroy that gold enemy specifically and watch the Score number. Before destroying it, also watch how it moves compared to the rest of its own wave.",
      cl(["It awards 50 points - clearly more than a normal kill's 5-15", "It moves left-right on its own, visibly faster than the regular formation below it", "It moves smoothly and continuously - it does NOT pause or stutter every time it (or anyone else) reaches an edge", "It stays gold the whole time it's alive, not just during the hit-flash the instant it's destroyed"])],
    ["No Bonus Enemy on Odd Waves", [], "Play through an odd-numbered wave (Wave 1 or Wave 3) and look for a gold enemy.",
      cl(["No gold/bonus enemy appears - only even-numbered waves get one"])],
    ["Bonus Enemy Alone Still Reverses", [], "During Wave 2, destroy every regular enemy in the row and leave only the gold bonus enemy alive.",
      cl(["The lone bonus enemy keeps marching side to side, still steps down and reverses direction normally at its own screen edges", "It does NOT get stuck pinned against one edge, unable to reverse"])],
    ["Interrupted Bonus Spawn Doesn't Leak Into Later Waves", ["BUG"], "During Wave 2, press R to restart WHILE the bonus enemy hasn't appeared yet (within the first second of the wave starting), then play normally back through to Wave 2 again.",
      cl(["Only ONE gold bonus enemy ever appears for that Wave 2 - never two (confirms BonusTimer.stop() in clear_enemies() is actually cancelling the pending spawn)", "Wave 2 requires clearing every regular enemy AND the one bonus enemy before it advances - it does not end early with real enemies still visibly on screen", "Wave 3 never starts with a Wave 2 enemy still present"])],
  ]),

  ...section("7. Stretch Feature - Formation Marching", "The formation movement system, including the fully-independent bonus-enemy design built in from the first draft.", [
    ["Formation Moves As One Group", [], "Reach Wave 2 and watch the regular (non-gold) formation's movement pattern as a group.",
      cl(["The whole REGULAR formation moves together side to side, turning and stepping down at the same moments", "The bonus enemy is NOT part of that shared rhythm - it moves on its own pace and schedule, and that's expected, not a bug", "Enemies are NOT each independently descending down their own lane the way Wave 1 and Wave 3 do"])],
    ["Formation Steps Down & Reverses", [], "Keep watching Wave 2 until the formation reaches the edge of its movement lane.",
      cl(["The entire formation steps down together a small amount", "The entire formation reverses direction and continues marching sideways", "The formation does NOT immediately drop straight to the bottom of the screen on the very first frame after spawning"])],
    ["Formation Escalates & Feels Distinct", [], "Compare how Wave 2 feels to how Wave 1 and Wave 3 felt, and keep watching Wave 2 across several step-downs if it runs long.",
      cl(["Wave 2 clearly reads as a different, more organized-looking threat than Waves 1 and 3", "The formation's side-to-side speed is noticeably quicker after several step-downs than it was right when the wave spawned, but caps out rather than escalating forever"])],
    ["Shot Enemies Don't Shortcut the March", [], [
        "This test works best with two separate attempts, one for each scenario below - restart between them.",
        "Scenario A: during Wave 2, shoot the enemy on the side OPPOSITE the formation's current movement direction (the trailing side).",
        "Scenario B: during Wave 2, shoot the LEADING enemy - the one closest to the direction the formation is currently moving.",
      ],
      cl(["Scenario A: the remaining formation still marches all the way to the real edge before stepping down and reversing", "Scenario B: the remaining formation still marches all the way to the real edge before stepping down and reversing - removing the former leader doesn't cause an early reversal"])],
  ]),

  ...section("8. Stretch Feature - Destructible Shields", "Includes the Godot-specific explicit is_being_destroyed-flag fix for the Bullet/Shield double-kill race - see shield.gd's note in the Complete Codebase.", [
    ["Shield Absorbs a Hit", [], "Let an enemy descend into a Shield (don't shoot it first - let the Shield do the work).",
      cl(["The enemy is destroyed", "The Shield's color visibly changes to its first damage color"])],
    ["Shield Breaks After Enough Hits", [], "Keep letting enemies hit the SAME Shield until it's been hit enough times to use it up.",
      cl(["The Shield changes color again on its next-to-last hit", "The Shield disappears entirely once its hit count reaches zero"])],
    ["Shield Kill Still Clears the Wave", [], "After a Shield (not a Bullet) destroys the last enemy needed to clear a wave, watch whether the wave actually advances.",
      cl(["The wave still clears normally, exactly as if a Bullet had gotten that last kill"])],
    ["Bullet + Shield Same-Instant Race", ["BUG"], "If you can manage it, time a shot so a Bullet and a Shield both reach the same enemy at nearly the same instant.",
      cl(["Only ONE kill is registered for that enemy, not two", "The wave does not clear early while another enemy is still visibly on screen"])],
  ]),

  ...section("9. Stretch Feature - Power-Up", "", [
    ["Power-Up Collected", [], "Wait for a power-up to drop (every 8-15 seconds while the game is active, timed randomly) and fly the Player into it.",
      cl(["The power-up disappears on contact", "The Player's fire rate is noticeably faster for a few seconds afterward"])],
    ["Power-Up Effect Expires", [], "After collecting a power-up, keep playing and wait for its effect to run out on its own.",
      cl(["Fire rate returns to normal without you having to do anything"])],
    ["Uncollected Power-Up Despawns", [], "Let a power-up fall all the way to the bottom of the screen without flying into it.",
      cl(["It disappears on its own rather than lingering on screen forever"])],
  ]),

  ...section("10. Title/Game-Over Screen", "Specifically the fade/centering polish applying consistently across all three banners.", [
    ["All Three Banners Consistent", ["BUG"], "In one sitting, re-check the title screen, a win screen, and a lose screen back to back.",
      cl(["All three use the same centered, gradually-faded-in presentation", "None of the three pops in instantly", "None of the three sits off-center while the others look polished"])],
  ]),

  ...section("11. Full Playthrough", "One clean run start to finish.", [
    ["Full Clean Playthrough", [], "Play one complete run start to finish: the title screen, all 3 waves (mixing kills and escapes, and including at least one Shield hit and one power-up pickup along the way), a win or a loss at the end, then a restart.",
      cl(["Nothing about the experience feels broken", "Nothing is silent when it shouldn't be", "Nothing looks visually wrong", "This is the final sanity check before calling the Godot project Code Complete"])],
  ]),

  h1WithCheckbox("Sign-Off", "☐ Code Complete      ☐ Not Yet"),
  new Paragraph({
    spacing: { before: 200 },
    tabStops: [{ type: TabStopType.RIGHT, position: CONTENT_WIDTH, leader: LeaderType.UNDERSCORE }],
    children: [new TextRun("Date tested: _______________     Tested by:\t")],
  }),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Complete Codebase - Godot Test Plan") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("Godot_Manual_Play_Test_Plan.docx", buffer);
  console.log("done (docx)");
});

buildFillableTestPlanPdf("Godot_Manual_Play_Test_Plan_Fillable.pdf", {
  title: "Godot (GDScript) - Manual Play Test Plan",
  subtitle: "Semester 1 Capstone - Code Complete Checklist (Fillable)",
  intro: [
    "This is the fillable digital version of the Godot Manual Play Test Plan - same tests, same order, same content as the printable Word/PDF, but with real checkboxes and text fields you can click and type into on-screen and save.",
    "Work through every section in order. Check off each Expected Result item as you confirm it, mark the Result radio button (Pass/Fail/N/A), and use the Tester Comments box at the end of a section to log anything that failed before moving on.",
  ],
  sections: fillableSections,
}).then(() => console.log("done (fillable pdf)"));
