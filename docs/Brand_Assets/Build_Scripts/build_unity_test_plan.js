const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, ShadingType, Table, TableRow, TableCell, BorderStyle, WidthType, VerticalAlign, LevelFormat, TabStopType, LeaderType, HeightRule } = require("docx");
const brand = require("./brand.js");
const { buildFillableTestPlanPdf } = require("./fillable_test_plan_lib.js");

const CONTENT_WIDTH = 9360;

function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] }); }
// Heading with the Pass/Fail (or Code Complete) checkbox right-aligned to the margin, title left-aligned.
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
function numbered(text, level = 0) { return new Paragraph({ numbering: { reference: "numbers", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }

// Prefixes every item with an open checkbox, for use in an Expected Result cell
// that lists several things the tester needs to individually confirm/tick off.
function cl(items) { return items.map(t => "☐ " + t); }

const border = { style: BorderStyle.SINGLE, size: 2, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };
function headerCell(text, width) {
  return new TableCell({ borders, width: { size: width, type: WidthType.DXA },
    shading: { fill: brand.NAVY2, type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 120, right: 120 },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ children: [new TextRun({ text, bold: true, color: "FFFFFF", size: 18 })] })] });
}
// A cell that can hold either a single string or an array of lines/checklist items,
// each rendered as its own paragraph so nothing runs together and checkbox items
// each sit on their own row within the cell.
function textLinesCell(width, content, opts = {}) {
  const lines = Array.isArray(content) ? content : [content];
  return new TableCell({ borders, width: { size: width, type: WidthType.DXA },
    shading: { fill: opts.fill || "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 60, bottom: 60, left: 100, right: 100 },
    verticalAlign: VerticalAlign.TOP,
    children: lines.map((t, i) => new Paragraph({ spacing: { after: i === lines.length - 1 ? 0 : 40 }, children: [new TextRun({ text: t, size: 18 })] })) });
}

// Badge color key for the compact iconography line under a Test Title.
const FLAG_INFO = {
  IDE:   { label: "▶ IDE ONLY",     color: "1C4A86" }, // navy2 - can only be run in the Editor's Play mode, not a standalone Build
  BUG:   { label: "↻ REGRESSION",   color: "B00020" }, // red - exists specifically to catch a bug that actually happened
  EYES:  { label: "◎ 2 TESTERS",    color: "2E7D32" }, // green - recommend a helper watching while the tester triggers it
  FAST:  { label: "◆ FAST",         color: "8A6D1E" }, // gold_text - happens quickly, consider the Inspector slow-down technique
};

// The Steps cell: Test Title (bold, slightly larger) on its own first line,
// then an iconography line of any flags that apply, then the normal step text.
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

// Pass/Fail/N/A cell - each checkbox on its own line so none ever wraps.
// N/A is for a test that can't apply to this run (e.g. an IDE-only test
// being executed against a standalone Build) - it counts the same as Pass
// for scoring purposes, so a run isn't penalized for something it couldn't do.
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
// row = [title, flags[], stepsText, expectedResultCl]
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
// Plain reference table (no #/Result columns) - used for the Editor-windows
// glossary and the iconography key, so those can stay compact up front.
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

// A single wide box, as wide as the test table, tall enough for a few handwritten lines.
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
// Captured in parallel with every section() call so the fillable PDF (built
// at the bottom of this file via fillable_test_plan_lib.js) is generated
// from the exact same row data as the printable Word/PDF - never a second,
// hand-maintained copy that could drift from it.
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
  ...brand.titleBlock("Unity (C#) - Manual Play Test Plan", "Semester 1 Capstone - Code Complete Checklist"),
  p("This is a manual, play-by-hand test plan - no automated tests, no unit tests, just running the actual game and confirming each behavior. This document is self-contained: every step tells you exactly what to click and where to look, and every \"check all of these\" test spells out each individual item as its own checkbox in the Expected Result column. You should not need to have any other document open to execute it."),
  p("Work through every section in order; a section near the bottom assumes everything above it already passes. If anything fails, fix it, rebuild, and re-run that section (and anything after it that could plausibly be affected) before continuing - don't skip ahead on a failing section."),
  p("When every box below is checked Pass (or N/A), this project is Code Complete and becomes the master model for the next engine. Any Fail should be logged in that section's Tester Comments box (what you did, what you expected, what actually happened) before moving on to fix it - that log is worth keeping even after the bug's fixed.", { bold: true }),
  p("This plan runs the same way whether you're testing inside the Unity Editor's Play mode or against a standalone Build - it's one plan, not two. Some tests can only be performed in the Editor (anything that involves pausing play and inspecting a GameObject's fields, for instance - a Build has no Inspector). Those are marked ▶ IDE ONLY below; if you're testing a Build, check N/A for those instead of Pass or Fail. Everything else should hold in both.", { italics: true, color: "555555" }),

  h1("Unity Editor Windows You'll Need"),
  p("A quick reference for the handful of Editor windows this test plan refers to by name below. Unity opens several of these by default, but your own layout may have one closed or moved - if a step below tells you to look at a window you don't see on screen, come back here.", { italics: true, color: "555555" }),
  refTable(["Window", "If it's not already open/visible", "What you'll use it for"], [1600, 3360, 4400], [
    ["Hierarchy", "Menu bar: Window > General > Hierarchy", "Lists every GameObject currently in the scene. Usually docked on the left side of the Editor."],
    ["Inspector", "Menu bar: Window > General > Inspector - or just click any GameObject in the Hierarchy, or any asset in the Project window", "Shows every component and field on whatever you've currently selected. Usually docked on the right side of the Editor."],
    ["Project", "Menu bar: Window > General > Project", "Shows every file in the project - scripts, prefabs, sprites, sounds. Usually docked at the bottom of the Editor."],
    ["Console", "Menu bar: Window > General > Console", "Shows compiler errors (red) and warnings (yellow). Usually docked as a tab at the bottom of the Editor, next to Project."],
    ["Game view", "Opens automatically when you press Play - or Menu bar: Window > General > Game", "Shows what the actual game looks like while running. This is where you'll do all of the actual play-testing below."],
    ["Play button", "Always visible - a triangular ▶ icon at the top-center of the Editor window", "Starts/stops Play mode, the Editor's own way of running the game without building a standalone executable."],
  ]),

  h1("Testing Techniques"),
  p("A few habits that make the tests below faster and more reliable to run, especially the ones that happen quickly or need a value confirmed under the hood. Referenced from individual tests below by the ▶, ↻, ◎, and ◆ badges - see the key below.", { italics: true, color: "555555" }),
  refTable(["Badge", "Meaning"], [2600, 6760], [
    ["▶ IDE ONLY", "This test can only be performed in the Unity Editor's own Play mode - it needs the Inspector, the ability to pause, or another Editor-only window. Testing a standalone Build? Mark this one N/A instead of Pass/Fail."],
    ["↻ REGRESSION", "This test exists specifically because this exact thing broke once before. It may look oddly specific, or like it's testing something obvious - that's the point. A regression test's job is to make sure a fixed bug stays fixed."],
    ["◎ 2 TESTERS", "Recommended, not required: have a second person watch the Game view (or the Inspector) while you trigger the test, especially for anything that happens in under a second. A second set of eyes catches what the person at the keyboard is too busy to see."],
    ["⏱ FAST", "This happens quickly, even by Editor standards. Use the pause-and-inspect technique below, or temporarily slow a relevant value down in the Inspector, rather than trying to eyeball it at full speed."],
  ]),
  h3("Pausing and Inspecting (IDE only)"),
  p("While the game is running in the Editor, the Play button area has a Pause button (two vertical bars) next to it. Pause freezes the game exactly where it is - the Game view stops updating, but the Hierarchy and Inspector stay fully interactive. Click any GameObject in the Hierarchy while paused and its Inspector shows you its exact CURRENT values (not its starting values) - this is how you confirm something like a Shield's remaining Lives mid-game, not just at the start. Press Pause again (or Play) to resume.", { italics: true, color: "555555" }),
  h3("One Thing at a Time"),
  p("When a test is hard to isolate, restart and test only the one behavior you're unsure of, even if that means a lot of restarts. It feels slower in the moment but is almost always faster overall than trying to read three things happening at once and guessing which one actually failed.", { italics: true, color: "555555" }),
  h3("A Second Pair of Eyes"),
  p("For anything marked ◎ above, ask someone nearby to just watch the screen (or the Inspector) while you play, and tell you what they saw right after. You can't watch the HUD, the enemy formation, AND your own keypresses at the same time - a second person can watch the one thing you can't.", { italics: true, color: "555555" }),
  h3("Slowing Things Down On Purpose"),
  p("Many of the numbers this project uses (speeds, intervals, cooldowns) are public Inspector fields specifically so they can be tweaked without touching code. If a test is too fast to follow, pause the game, lower the relevant speed/interval in the Inspector, and resume - you're not changing what's being tested, just how fast it happens. Remember to put the value back afterward, or just stop Play mode (Inspector edits made during Play mode don't persist once you stop, which is actually convenient here - no cleanup needed).", { italics: true, color: "555555" }),

  ...section("0. Prerequisites - Setup Checklist", "Confirm every one of these before testing anything else. A failure here will cause confusing, hard-to-diagnose failures in every section below, for reasons that have nothing to do with the feature actually being tested - so don't skip ahead even if you're confident everything's already set up. Every check in this section is done through the Editor's own Project/Hierarchy/Inspector windows and has no standalone-Build equivalent - treat this entire section as ▶ IDE ONLY; if you're testing a Build, check N/A straight down this whole section instead of working through it.", [
    ["No Console Errors or Warnings", [], "Open the project in the Unity Editor and let it finish compiling (watch for a small progress spinner in the bottom-right corner of the Editor window while it compiles). Open the Console window if it isn't already visible: Window > General > Console in the menu bar (it's often already docked as a tab at the bottom of the Editor).",
      cl(["No red error messages appear in the Console", "No yellow warning messages appear in the Console"])],
    ["Core Hierarchy Objects Present", [], "Open the Hierarchy window if it isn't already visible (Window > General > Hierarchy). Look down the list of GameObjects in the scene.",
      cl(["GameManager is present and enabled (its checkbox in the Hierarchy is checked)", "EnemySpawner is present and enabled", "Player is present and enabled", "Canvas is present, with ScoreText, LivesText, and WaveText as child objects underneath it", "HUD is present and enabled", "PowerUpSpawner is present and enabled", "FormationController is present and enabled", "At least one Shield object (e.g. Shield_1) is present and enabled"])],
    ["Prefabs Exist", [], "Open the Project window if it isn't already visible (Window > General > Project). Find your Prefabs folder.",
      cl(["An Enemy prefab exists", "A Bullet prefab exists", "An Explosion prefab exists", "A PowerUp prefab exists"])],
    ["Tags Set (Enemy / Player / Bullet)", [], "In the Project window, click the Enemy prefab once to select it (single-click, not double-click). Look at the Tag dropdown near the top of the Inspector panel (Window > General > Inspector if it isn't already visible). Repeat for the Bullet prefab. Then click the Player GameObject in the Hierarchy and check its Tag dropdown too.",
      cl(["Enemy prefab's Tag = Enemy", "Bullet prefab's Tag = Bullet", "Player GameObject's Tag = Player"])],
    ["GameManager Fields Assigned", [], "With GameManager selected in the Hierarchy, look at the Inspector for its Game Manager (Script) component. None of the fields below should say \"None\".",
      cl(["Spawner is assigned", "Formation Controller is assigned", "Life Lost Sound is assigned", "Game Over Sound is assigned", "Win Sound is assigned", "Wave Clip is assigned", "Game Start Sound is assigned"])],
    ["EnemySpawner Fields Assigned", [], "With EnemySpawner selected in the Hierarchy, look at the Inspector for its Enemy Spawner (Script) component.",
      cl(["Enemy Prefab is assigned"])],
    ["Enemy Prefab Inspector", [], "In the Project window, select the Enemy prefab and look at its Inspector.",
      cl(["Explosion Prefab is assigned", "Sprite Renderer is assigned", "Flash Sprite is assigned", "Normal Sprite is EMPTY (this one should NOT be filled in - the script fills it in automatically the first time the game runs)", "A Box Collider 2D component is present, with its \"Is Trigger\" checkbox checked"])],
    ["Bullet Prefab Inspector", ["BUG"], "In the Project window, select the Bullet prefab and look at its Inspector.",
      cl(["Speed has a number in it (default 6)", "Hit Sound is assigned", "A Rigidbody 2D component is present, with Body Type set to KINEMATIC (not Dynamic)", "A Box Collider 2D component is present, with its \"Is Trigger\" checkbox checked", "An Audio Source component is present", "Tag = Bullet"])],
    ["Explosion Prefab Inspector", [], "In the Project window, select the Explosion prefab and look at its Inspector.",
      cl(["A Sprite Renderer component is present (no script fields to check here - Explosion.cs doesn't have any)"])],
    ["Player Audio Source Count", [], "Select the Player GameObject in the Hierarchy. In its Inspector, count how many Audio Source components are attached (scroll down if needed).",
      cl(["Exactly TWO separate Audio Source components are present, not one shared between both scripts"])],
    ["Player Audio Source Loop Settings", [], "Still on Player's Inspector, open EACH of the two Audio Source components one at a time and check the Play On Awake and Loop checkboxes partway down each one.",
      cl(["The shoot-sound Audio Source: Play On Awake UNCHECKED, Loop UNCHECKED", "The walking-beep Audio Source: Play On Awake UNCHECKED, Loop CHECKED"])],
    ["Player Collider2D + Tag", [], "Still on Player's Inspector, look for a Collider2D component (Circle Collider 2D or Box Collider 2D), and check the Tag dropdown near the top of the Inspector.",
      cl(["A Collider2D component is present", "Its \"Is Trigger\" checkbox is checked", "Player's Tag = Player"])],
    ["Player (Script) Fields", [], [
        "Player has TWO scripts attached: Player.cs and PlayerMovement.cs - easy to miss since both sit on an object simply named \"Player\". This step is about the Player (Script) component specifically, not Player Movement (Script) below - check the component's own header in the Inspector before reading its fields.",
        "Find the Player (Script) component.",
      ],
      cl(["Bullet Prefab is assigned", "Fire Cooldown Max has a number in it (default 0.2)", "Bullet Y Offset has a number in it (default 0.7)", "Audio Src is assigned, and it's the SHOOT-sound Audio Source (not the walking-beep one) - to verify, right-click the Audio Src field in the Inspector, choose Properties, and confirm the Audio Clip shown is your shoot sound effect"])],
    ["PlayerMovement (Script) Fields", [], [
        "This is the OTHER of Player's two scripts - Player Movement (Script), not Player (Script) above. Confirm the component header before reading its fields; it's easy to assume you're still looking at the first one.",
        "Find the Player Movement (Script) component.",
      ],
      cl(["Sprite Default, Sprite Left, Sprite Right, Sprite Up, and Sprite Down are all five assigned", "Sr is assigned", "Walking Beep is assigned, and it's the WALKING-BEEP Audio Source (not the shoot-sound one) - to verify, right-click the Walking Beep field in the Inspector, choose Properties, and confirm the Audio Clip shown is your footstep/walk sound", "X Boundary and Y Boundary both have numbers in them (defaults 8 and 4.5)"])],
    ["HUD Fields Assigned", [], "Select the HUD GameObject in the Hierarchy and look at its Inspector.",
      cl(["Score Text is assigned", "Lives Text is assigned", "Wave Text is assigned"])],
    ["Shield Fields (Each Shield)", [], "Select EACH Shield GameObject in the Hierarchy one at a time (Shield_1, Shield_2, and so on) and check its Inspector for all of the following, every time.",
      cl(["Hits Remaining has a number in it (default 3)", "Sprite Renderer is assigned", "Damage Colors array Size is exactly ONE LESS than Hits Remaining, with that many colors filled in (e.g. Hits Remaining = 3 means Damage Colors Size = 2)", "A Box Collider 2D component is present, with its \"Is Trigger\" checkbox checked", "A Rigidbody 2D component is present, with Body Type set to Kinematic"])],
    ["PowerUp / PowerUpSpawner Fields", [], "Select PowerUpSpawner in the Hierarchy and look at its Inspector, then separately select the PowerUp prefab in the Project window and look at its Inspector.",
      cl(["PowerUpSpawner's Power Up Prefab is assigned", "PowerUpSpawner's Min Interval and Max Interval both have numbers in them (defaults 8 and 15)", "PowerUp prefab's Fall Speed has a number in it (default 1)", "PowerUp prefab has a Box Collider 2D component with its \"Is Trigger\" checkbox checked", "PowerUp prefab has a Rigidbody 2D component with Body Type set to Kinematic"])],
    ["FormationController Fields", [], "Select FormationController in the Hierarchy and look at its Inspector.",
      cl(["Move Speed, Speed Ramp Per Edge, Step Down, and X Boundary all have numbers in them (defaults 3, 1.2, 0.5, and 8)", "X Boundary is not set below about 6.5"])],
    ["Canvas Scales Correctly", ["BUG"], ["Select the Canvas GameObject in the Hierarchy and look at its Canvas Scaler component. Then select each of ScoreText, LivesText, and WaveText one at a time and check their RectTransform in the Inspector - the Anchor Preset (top-left icon), the Pivot X/Y fields directly under it, the Width/Height, and Pos X/Y.", "Anchor Preset alone does NOT move Pivot - if Pivot is still Unity's default (0.5, 0.5) while Anchor is a corner, the object straddles the edge instead of sitting inside it. Hold Shift+Alt while clicking a preset to set Anchor, Pivot, and position together."],
      cl(["Canvas Scaler's UI Scale Mode = Scale With Screen Size", "Reference Resolution = 1280 x 720", "Screen Match Mode = Match Width Or Height, slider at 0.5",
          "ScoreText: Anchor top-left, Pivot 0/1, Size 370 x 95, Pos X 20, Pos Y -20",
          "WaveText: Anchor top-center, Pivot 0.5/1, Size 370 x 95, Pos X 0, Pos Y -20",
          "LivesText: Anchor top-right, Pivot 1/1, Size 240 x 95, Pos X -20, Pos Y -20",
          "All three fully visible on screen - no letters or numbers clipped at any edge"])],
  ]),

  ...section("1. Title Screen & Start", "Covers Lesson 14's title-screen stretch feature and this session's Space-key fire-guard fix.", [
    ["Title Screen Fades In, Centered", ["BUG"], "Press the Play button at the top-center of the Editor window. Don't touch any other keys yet - just watch the Game view (it opens automatically when you press Play).",
      cl(["Text reads \"Kestrel Watch\" and \"Press SPACE to begin your watch\"", "The text fades in gradually over about half a second - it does not pop in instantly", "That text is horizontally centered on the actual screen, not just centered inside an off-center box", "No enemies are visible anywhere on screen", "No sound is playing"])],
    ["Space Starts the Game", [], "Press the Space key on your keyboard to start.",
      cl(["The title text disappears", "A game-start sound plays exactly once", "Wave 1's enemies spawn on screen (5 of them)", "The Player does NOT also fire a bullet on that same Space press"])],
    ["R Does Nothing Before Game Starts", [], "Immediately after starting (within the first second or two), press the R key.",
      cl(["Nothing happens - R only works once the game has ended (covered in Section 6 below)"])],
  ]),

  ...section("2. Core Movement & Shooting (Level 1/2)", "The original Lesson 2-3 mechanics, unchanged in behavior.", [
    ["Movement, Boundaries, Sprite & Sound", [], "With the game running, hold each arrow key (Up, Down, Left, Right) one at a time for a couple of seconds, then release it.",
      cl(["The Player moves smoothly in the pressed direction", "The Player's sprite SWAPS to the matching directional sprite (left/right/up/down) while moving - this is a sprite swap, not a rotation/flip, so don't expect the character to visually turn", "The Player stays within the play area and can reach every edge with no visible gap, and never moves past its edges, no matter how long you hold a key (see the Setup Guide's camera-calibration note if there's a visible gap)", "Releasing the key returns the Player to its default (idle) sprite", "A walking/beep sound loops continuously while moving and stops the instant you release the key", "The Player's sprite blinks on and off (visibly flickers) while moving"])],
    ["Firing Rhythm & Bullet Flash", ["FAST"], "Press (don't hold) the Space key once, watch what happens, then press it several more times in a row at a quick but deliberate pace. Separately, try HOLDING Space down continuously for a few seconds without releasing it.",
      cl(["Each individual press of Space fires exactly one bullet - one press, one bullet, every time", "Holding Space down does NOT cause continuous automatic fire - by design, a NEW press is required for every shot, even if the cooldown has already expired", "Pressing Space again before the short cooldown expires does nothing (no bullet, no sound) until the cooldown clears", "Each bullet travels upward and disappears once it goes off the top of the screen if it doesn't hit anything", "Each shot plays a sound", "Each bullet briefly flashes yellow and grows slightly larger right when it spawns, fading back to its normal look after roughly a tenth of a second"])],
    ["Hit Reaction & Explosion", ["FAST"], "Aim at an enemy and hit it with a bullet.",
      cl(["The enemy visibly flickers (flashes, then returns to normal)", "An explosion appears at the enemy's position and grows slightly larger before disappearing", "A hit sound plays", "Both the enemy and the bullet that hit it are gone shortly afterward"])],
  ]),

  ...section("3. Waves, Score, Lives (Level 2)", "Confirms the wave/score/lives systems and the historical Stalemate-bug fix all still hold under normal play.", [
    ["Wave 2 Clears & Escalates", [], "Destroy every enemy in Wave 1 by shooting them, without letting any reach the bottom of the screen.",
      cl(["A \"Wave 2!\" message flashes briefly on screen", "A wave-clear sound plays", "Wave 2's enemies spawn (6 of them) and march as a formation (see Section 7)", "The formation's side-to-side pace clearly reads as a real threat, and gets visibly quicker each time it steps down - if this is hard to judge by eye, use the Testing Techniques above (a second pair of eyes, or temporarily lowering Move Speed in the Inspector to compare runs)"])],
    ["Escape Still Counts Toward Wave Clear", [], "On a later wave, let at least one enemy reach the bottom of the screen without shooting it.",
      cl(["A life is lost (watch the Lives number in the HUD at the top of the Game view)", "A life-lost sound plays", "That enemy still counts toward clearing the wave - the wave is still able to finish even though that enemy wasn't shot"])],
    ["Mixed Clear Still Advances Wave", [], "Clear one full wave using a mix - shoot some enemies and let others reach the bottom.",
      cl(["The wave still advances to the next one once every enemy from that wave is accounted for, regardless of whether each one was shot or escaped"])],
    ["HUD Updates Immediately", [], "Watch the HUD at the top of the Game view throughout a full wave - specifically the Score, Lives, and Wave numbers, right after every kill, every escape, and every wave change.",
      cl(["Score updates immediately after every kill - no delay", "Lives updates immediately after every escape - no delay", "Wave updates immediately when a new wave starts - no delay", "None of the three numbers ever appears frozen, stale, or wrong for what just happened"])],
    ["Game Over Fade & Centering", [], "Let all 3 lives run out (let enemies reach the bottom instead of shooting them, or take hits until lives reach 0).",
      cl(["\"Game Over - Press R to Restart\" fades in gradually over about half a second (not an instant pop-in)", "That text appears centered on the actual screen", "A game-over sound plays exactly once"])],
    ["Win Fade & Centering", [], "On a separate run, clear all 3 waves completely without losing all your lives.",
      cl(["\"You Win! Press R to Restart\" fades in the same gradual way", "That text appears centered on the actual screen", "A win sound plays exactly once"])],
  ]),

  ...section("4. Restart", "Confirms ResetGame() actually returns the game to a true starting state, including the newer Shield-reset and formation-speed-reset fixes.", [
    ["Restart Resets Core State", [], "After a win or loss screen is showing, press the R key.",
      cl(["Score resets to 0", "Lives resets to 3", "Wave resets to 1", "Wave 1's 5 enemies spawn fresh on screen - not wherever the previous run happened to leave off"])],
    ["Restart Restores Shields", ["IDE", "BUG"], [
        "Start a new run and let at least one Shield take a hit but survive, and let a SEPARATE Shield take enough hits to be fully destroyed (disappear). Pause the game (the Pause button next to Play) and select each of those two Shields in the Hierarchy - check their Hits Remaining value in the Inspector matches what you'd expect given the hits each took, then resume.",
        "Lose or win that run and press R to restart. Pause again and select each Shield.",
      ],
      cl(["Every Shield - including the one that was fully destroyed - is back to its starting Hits Remaining value (check the Inspector while paused)", "Every Shield is back to its original color", "The Shield that had fully disappeared is visible and active again, not still missing"])],
  ]),

  ...section("5. Level 3 Polish - Variety & Feel", "The \"pick any that interest you\" options from Lessons 4-10 that the Complete Codebase builds in as a full set rather than a student's personal pick of one or two.", [
    ["Striped Row Coloring", [], "Watch a full wave of normal (non-gold/bonus) enemies spawn and descend.",
      cl(["Enemies visibly alternate between two shades of red/pink in a striped pattern by spawn order - not all one uniform color"])],
    ["Score Variety 5-15", [], "Destroy several normal enemies in a row and watch the Score number after each one.",
      cl(["Each kill awards a different point value somewhere between 5 and 15 - not always the exact same number"])],
    ["Per-Enemy Lane Speed Variation", [], "Watch several enemies descending in lane mode (an odd-numbered wave - Wave 1 or Wave 3) for a few seconds.",
      cl(["Enemies are visibly moving at slightly different speeds from each other - not in perfect lockstep"])],
    ["Title/Win/Lose Text Centered", ["BUG"], "Across one playthrough, look specifically at the title screen text, the win text, and the lose text.",
      cl(["Title text is horizontally centered on the actual screen", "Win text is horizontally centered on the actual screen", "Lose text is horizontally centered on the actual screen", "None of them sits off toward one edge of the screen"])],
  ]),

  ...section("6. Stretch Feature - Bonus Enemy", "Lesson 14 stretch option 1 of 5.", [
    ["Gold Bonus Enemy Appears", [], "Reach Wave 2 (an even-numbered wave). The row spawns first; watch for one more enemy to join a beat later.",
      cl(["Exactly one extra enemy joins the wave a short moment (under a second) after the rest of the row, at the same row height - not in a separate line above it", "That enemy is visibly gold-tinted, overriding the striped red/pink pattern from Section 5"])],
    ["Bonus Enemy Score & Speed", ["BUG"], "Destroy that gold enemy specifically and watch the Score number. Before destroying it, also watch how it moves compared to the rest of its own wave.",
      cl(["It awards 50 points - clearly more than a normal kill's 5-15", "It moves left-right on its own, visibly faster than the regular formation below it - not held back to the same pace", "It moves smoothly and continuously - it does NOT pause or stutter every time it (or anyone else) reaches an edge", "It stays gold the whole time it's alive, not just during the hit-flash the instant it's destroyed"])],
    ["No Bonus Enemy on Odd Waves", [], "Play through an odd-numbered wave (Wave 1 or Wave 3) and look for a gold enemy.",
      cl(["No gold/bonus enemy appears - only even-numbered waves get one"])],
    ["Bonus Enemy Alone Still Reverses", ["BUG"], "During Wave 2, destroy every regular enemy in the row and leave only the gold bonus enemy alive.",
      cl(["The lone bonus enemy keeps marching side to side, still steps down and reverses direction normally at its own screen edges", "It does NOT get stuck pinned against one edge, unable to reverse"])],
    ["Interrupted Bonus Spawn Doesn't Leak Into Later Waves", ["BUG"], "During Wave 2, press R to restart WHILE the bonus enemy hasn't appeared yet (within the first second of the wave starting), then play normally back through to Wave 2 again.",
      cl(["Only ONE gold bonus enemy ever appears for that Wave 2 - never two", "Wave 2 requires clearing every regular enemy AND the one bonus enemy before it advances - it does not end early with real enemies still visibly on screen", "Wave 3 never starts with a Wave 2 enemy still present"])],
  ]),

  ...section("7. Stretch Feature - Formation Marching", "Lesson 14 stretch option 2 of 5 - also where this session's xBoundary bug, the Enemy-speed-variance interaction, and the escalating-speed fix were found.", [
    ["Formation Moves As One Group", [], "Reach Wave 2 and watch the regular (non-gold) formation's movement pattern as a group - the gold bonus enemy from Section 6 is intentionally a separate case, covered by Tests 38-41.",
      cl(["The whole REGULAR formation moves together side to side, turning and stepping down at the same moments", "The bonus enemy is NOT part of that shared rhythm - it moves on its own pace and schedule, and that's expected, not a bug (see Section 6)", "Enemies are NOT each independently descending down their own lane the way Wave 1 and Wave 3 do"])],
    ["Formation Steps Down & Reverses", [], "Keep watching Wave 2 until the formation reaches the edge of its movement lane.",
      cl(["The entire formation steps down together a small amount", "The entire formation reverses direction and continues marching sideways", "The formation does NOT immediately drop straight to the bottom of the screen on the very first frame after spawning"])],
    ["Formation Escalates & Feels Distinct", ["BUG"], "Compare how Wave 2 feels to how Wave 1 and Wave 3 felt, and keep watching Wave 2 across several step-downs if it runs long.",
      cl(["Wave 2 clearly reads as a different, more organized-looking threat than Waves 1 and 3", "The formation's side-to-side speed is noticeably quicker after several step-downs than it was right when the wave spawned"])],
    ["Shot Enemies Don't Shortcut the March", [], [
        "This test works best with two separate attempts, one for each scenario below - restart between them.",
        "Scenario A: during Wave 2, shoot the enemy on the side OPPOSITE the formation's current movement direction (the trailing side).",
        "Scenario B: during Wave 2, shoot the LEADING enemy - the one closest to the direction the formation is currently moving.",
      ],
      cl(["Scenario A: the remaining formation still marches all the way to the real edge before stepping down and reversing - it doesn't reverse early just because the trailing enemy is gone", "Scenario B: the remaining formation still marches all the way to the real edge before stepping down and reversing - removing the former leader doesn't cause an early reversal based on where IT would have been"])],
  ]),

  ...section("8. Stretch Feature - Destructible Shields", "Lesson 14 stretch option 3 of 5 - also where this session's Rigidbody2D and double-kill-count bugs were found.", [
    ["Shield Absorbs a Hit", [], "Let an enemy descend into a Shield (don't shoot it first - let the Shield do the work).",
      cl(["The enemy is destroyed", "The Shield's color visibly changes to its first damage color"])],
    ["Shield Breaks After Enough Hits", [], "Keep letting enemies hit the SAME Shield until it's been hit enough times to use it up (matches that Shield's Hits Remaining value from Section 0).",
      cl(["The Shield changes color again on its next-to-last hit", "The Shield disappears entirely once its hit count reaches zero"])],
    ["Shield Kill Still Clears the Wave", [], "After a Shield (not a Bullet) destroys the last enemy needed to clear a wave, watch whether the wave actually advances.",
      cl(["The wave still clears normally, exactly as if a Bullet had gotten that last kill"])],
    ["Bullet + Shield Same-Instant Race", [], "If you can manage it, time a shot so a Bullet and a Shield both reach the same enemy at nearly the same instant (fire just as an enemy is about to reach a Shield).",
      cl(["Only ONE kill is registered for that enemy, not two", "The wave does not clear early while another enemy is still visibly on screen"])],
  ]),

  ...section("9. Stretch Feature - Power-Up", "Lesson 14 stretch option 4 of 5 - also where this session's Rigidbody2D and Player-Collider2D bugs were found.", [
    ["Power-Up Collected", [], "Wait for a power-up to drop (every 8-15 seconds while the game is active, timed randomly) and fly the Player into it.",
      cl(["The power-up disappears on contact", "The Player's fire rate is noticeably faster for a few seconds afterward"])],
    ["Power-Up Effect Expires", [], "After collecting a power-up, keep playing and wait for its effect to run out on its own.",
      cl(["Fire rate returns to normal without you having to do anything"])],
    ["Uncollected Power-Up Despawns", [], "Let a power-up fall all the way to the bottom of the screen without flying into it.",
      cl(["It disappears on its own rather than lingering on screen forever"])],
  ]),

  ...section("10. Title/Game-Over Screen", "Lesson 14 stretch option 5 of 5 - covered functionally in Sections 1 and 3; this section is specifically about the fade/centering polish from Section 5 applying consistently across all three.", [
    ["All Three Banners Consistent", ["BUG"], "In one sitting, re-check the title screen, a win screen, and a lose screen back to back.",
      cl(["All three use the same centered, gradually-faded-in presentation", "None of the three pops in instantly", "None of the three sits off-center while the others look polished"])],
  ]),

  ...section("11. Full Playthrough", "One clean run start to finish, paying attention to the whole experience rather than one feature at a time.", [
    ["Full Clean Playthrough", [], "Play one complete run start to finish: the title screen, all 3 waves (mixing kills and escapes, and including at least one Shield hit and one power-up pickup along the way), a win or a loss at the end, then a restart.",
      cl(["Nothing about the experience feels broken", "Nothing is silent when it shouldn't be", "Nothing looks visually wrong", "This is the final sanity check before calling the project Code Complete"])],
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
    headers: { default: brand.pageHeader("Complete Codebase - Unity Test Plan") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("Unity_Manual_Play_Test_Plan.docx", buffer);
  console.log("done (docx)");
});

// Fillable digital companion - same section/row data as the Word doc above,
// built standalone (not from the rendered PDF) so every form field lines up
// exactly. This is now the standard: every engine's test plan gets one.
buildFillableTestPlanPdf("Unity_Manual_Play_Test_Plan_Fillable.pdf", {
  title: "Unity (C#) - Manual Play Test Plan",
  subtitle: "Semester 1 Capstone - Code Complete Checklist (Fillable)",
  intro: [
    "This is the fillable digital version of the Unity Manual Play Test Plan - same tests, same order, same content as the printable Word/PDF, but with real checkboxes and text fields you can click and type into on-screen (Acrobat Reader, Preview, or most browsers' built-in PDF viewer) and save.",
    "Work through every section in order. Check off each Expected Result item as you confirm it, mark the Result radio button (Pass/Fail/N/A), and use the Tester Comments box at the end of a section to log anything that failed before moving on.",
  ],
  sections: fillableSections,
}).then(() => console.log("done (fillable pdf)"));
