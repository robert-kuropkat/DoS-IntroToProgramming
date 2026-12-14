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
function table(headers, widths, rows) {
  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: widths,
    rows: [
      new TableRow({ tableHeader: true, children: headers.map((t, i) => headerCell(t, widths[i])) }),
      ...rows.map((row, ri) => new TableRow({
        children: row.map((t, i) => bodyCell(t, widths[i], { fill: ri % 2 ? "F3F6FA" : "FFFFFF", mono: i === 1 }))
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
  ...brand.titleBlock("Unity (C#) - IDE Setup Guide", "Companion to the Complete Codebase - Semester 1 Capstone"),
  p("The code alone won't run - several fields only exist in the Inspector, and a few GameObjects/prefabs need to be built or confirmed by hand. This document covers every piece of that point-and-click setup, organized by GameObject, so you can work through it top to bottom in a fresh (or your own existing) project. Assumes you're starting from a project that already has Lessons 1-13's objects in place; sections marked NEW are what Lesson 14's five stretch features add."),

  h1("Scene Hierarchy"),
  p("The full hierarchy, as it exists in the course's own reference project. Indentation shows parent/child; (NEW) marks objects this deliverable adds on top of what Lesson 13 already had.", { italics: true, color: "555555" }),
  mono("Main Camera"),
  mono("Global Light 2D"),
  p(" "),
  p("First-Run Test Plan fix (Test 23): PlayerMovement.cs's xBoundary/yBoundary clamp (8 / 4.5) only lands exactly on the visible screen edge when Main Camera's own settings match. Confirm Main Camera is Orthographic with Size 4.5, and that the Game view's aspect is locked to 16:9 (the dropdown at the top-left of the Game view - default \"Free Aspect\" will stretch to whatever the window happens to be, which is what produces the small, uneven left/right gap some testers noticed). At 16:9 and Size 4.5, the visible half-width works out to 4.5 x 16/9 = 8 - exactly matching xBoundary - so the player can reach every edge with no gap and no clipping off-screen.", { italics: true, color: "B00020" }),
  mono("GameManager                      <- GameManager.cs"),
  mono("EnemySpawner                     <- EnemySpawner.cs"),
  mono("Enemies                          (empty parent - organizes spawned enemy instances, optional but tidy)"),
  mono("Player                           <- PlayerMovement.cs, Player.cs, tag: Player"),
  mono("Canvas"),
  mono("  ScoreText / LivesText / WaveText   (UI Text, read by HUD.cs)"),
  mono("HUD                              <- HUD.cs (references the three Text objects above)"),
  mono("EventSystem                      (auto-created by Unity when the first Canvas is added)"),
  p(" "),
  p("Second-pass fix: the HUD (Score/Lives/Wave text) can end up off-screen after changing Player Settings' Default Screen Width/Height or the Game view's aspect ratio, if the Canvas's Canvas Scaler component is left on its Unity default (Constant Pixel Size) - that mode positions UI elements using raw pixel offsets from a corner, which land in a completely different spot once the actual resolution changes out from under them. Select the Canvas and set its Canvas Scaler component: UI Scale Mode = \"Scale With Screen Size\", Reference Resolution = 1280 x 720 (matching the Build Guide's Default Screen Width/Height), Screen Match Mode = \"Match Width Or Height\" with the slider at 0.5.", { italics: true, color: "B00020" }),
  p("Then fix each Text object's Anchor AND Pivot - both, not just the anchor. The default center anchor with a large manual offset is what makes a position only correct at one specific resolution, but clicking a new Anchor Preset by itself does NOT move the Pivot (the X/Y fields directly under the Anchor Presets icon) - if Pivot is left at Unity's default (0.5, 0.5, dead center) while the Anchor is now, say, top-left, Pos X/Y no longer means what it looks like it means, and the object ends up straddling the edge instead of sitting inside it (this is exactly what \"the tops of the letters are cut off\" or \"only the last letter is visible\" looks like - the box is positioned correctly relative to its own CENTER, but its center isn't where you think it is relative to the corner). In the Anchor Presets picker, hold Shift+Alt while clicking a preset - this sets the Anchor, the Pivot to match it, AND the position, all in one step. (Shift alone sets the Pivot to match; Alt alone only sets position; Shift+Alt does both together - plain click-without-modifiers only moves the Anchor and is the one combination that leaves Pivot stranded.) If a plain click already happened and Pivot is still off, fix it directly: type the Pivot X/Y fields by hand to match the Anchor (0 for the left/top side the anchor sits on, 1 for the right/bottom side, 0.5 for centered). Use these values:", { italics: true, color: "B00020" }),
  table(["Object", "Anchor", "Pivot X / Y", "Width x Height", "Pos X", "Pos Y"], [1780, 1480, 1480, 1780, 1420, 1420], [
    ["ScoreText", "top-left", "0 / 1", "370 x 95", "20", "-20"],
    ["WaveText", "top-center", "0.5 / 1", "370 x 95", "0", "-20"],
    ["LivesText", "top-right", "1 / 1", "240 x 95", "-20", "-20"],
  ]),
  p("Width/Height (the Rect Transform's own Size fields, separate from Pos X/Y) aren't the bug here and don't need to change - they're listed for completeness, so every number on these three objects is accounted for in one place rather than split across two documents.", { italics: true, color: "555555" }),
  p("Treat those Pos X/Y numbers as a starting point, not gospel - nudge by eye once Pivot actually matches Anchor and you can see it against your own font size and HUD padding. Once Pivot and Anchor agree, Pos X/Y means exactly \"distance from that corner,\" and dragging the object by hand (or editing Pos X/Y directly) will hold at any resolution from then on - it's only unreliable to drag-and-fix BEFORE Pivot matches Anchor, since the object's effective reference point is still off-center from what it looks like.", { italics: true, color: "B00020" }),
  mono("PowerUpSpawner      (NEW)        <- PowerUpSpawner.cs"),
  mono("FormationController (NEW)        <- FormationController.cs"),
  mono("Shield_1, Shield_2, Shield_3 (NEW) <- Shield.cs  (3 separate placed instances, not spawned)"),
  p(" "),
  p("Enemy, Bullet, Explosion, and (NEW) PowerUp are PREFABS, not scene objects - they only exist in the Project window and get Instantiate()'d at runtime. Nothing to place in the hierarchy for them.", { italics: true, color: "555555" }),

  h1("Tags (Edit > Project Settings > Tags and Layers, or the Inspector's Tag dropdown)"),
  bullet("\"Enemy\" - on the Enemy prefab. Read by Bullet.cs's OnTriggerEnter2D and EnemySpawner.cs's ClearEnemies()."),
  bullet("\"Player\" - on the Player GameObject. Read by (NEW) PowerUp.cs's OnTriggerEnter2D."),
  bullet("\"Bullet\" - on the Bullet prefab. First-Run Test Plan fix: not read by any CompareTag() in this version of the code, but every other gameplay prefab is tagged for what it is, and Bullet was the one left as \"Untagged.\" Set it anyway - cheap now, and one less thing to retrofit if a future feature ever needs to tell a Bullet apart from anything else in a trigger callback."),

  h1("GameManager"),
  p("One component, GameManager.cs. All fields below are public, so they show up directly in the Inspector - nothing needs [SerializeField] guessing.", { italics: true, color: "555555" }),
  table(["Field", "What to assign"], [3200, 6160], [
    ["spawner", "Drag the EnemySpawner GameObject here."],
    ["formationController", "First-Run Test Plan fix - drag the FormationController GameObject here (see the Formation-Marching section below). ResetGame() uses this to put wave 2+'s march speed back to its starting value on restart, the same way it already resets every Shield. If left empty, Restart still works, but the formation's speed escalation carries over from the previous run instead of resetting."],
    ["lifeLostSound / gameOverSound / winSound / waveClip", "Your existing Lesson 12 sound effects (sfx_lifelost, sfx_gameover, sfx_win, sfx_wave or equivalent) - unchanged from before."],
    ["gameStartSound", "NEW - picked when the title screen's Space press starts the run. Any short confirmation/start sound works; reusing an existing clip (even sfx_wave) is completely fine if you don't want to source a new one."],
  ]),
  p("No Inspector field for the title text itself (\"Kestrel Watch\") or wave total - those are hardcoded in OnGUI()/Start() as literals, matching how the win/lose banner text has always worked since Lesson 10.", { italics: true, color: "555555" }),

  h1("EnemySpawner"),
  table(["Field", "What to assign"], [3200, 6160], [
    ["enemyPrefab", "Drag the Enemy prefab here."],
    ["bonusSpawnDelay", "NEW (First-Run Test Plan fix, Test 38-40). Default 0.75 (seconds) - how long after the rest of an even wave's row the bonus enemy spawns. That delay is what makes it genuinely start behind the row instead of needing a permanent spatial offset."],
  ]),

  h1("Enemy (prefab)"),
  p("Existing components: SpriteRenderer, BoxCollider2D (Is Trigger checked - Bullet's OnTriggerEnter2D needs this), tag Enemy, plus Enemy.cs.", { italics: true, color: "555555" }),
  table(["Field", "What to assign"], [3200, 6160], [
    ["explosionPrefab", "Drag the Explosion prefab here."],
    ["spriteRenderer", "Drag the Enemy prefab's own SpriteRenderer component here (usually itself - drag the GameObject into the field, Unity will resolve the component)."],
    ["flashSprite", "The white hit-flash sprite from Lesson 13 (enemy_invader_white or equivalent)."],
    ["normalSprite", "Leave EMPTY - Enemy.cs's own Start() fills this in automatically from whatever sprite is already showing, so hand-assigning it would just get overwritten."],
  ]),

  h1("Bullet (prefab)"),
  p("Existing components: SpriteRenderer, BoxCollider2D (Is Trigger checked), Rigidbody2D (Body Type: Kinematic - required for Unity's 2D physics to actually fire the trigger event at all; without a Rigidbody2D on at least one side of a trigger pair, OnTriggerEnter2D never fires), AudioSource, tag Bullet (see Tags above), plus Bullet.cs.", { italics: true, color: "555555" }),
  p("First-Run Test Plan fix: this used to say Dynamic with Gravity Scale 0. Kinematic is correct and matches Lesson 4's own Teacher's Key (and the Shield/PowerUp Rigidbody2Ds below) - Bullet already moves itself every frame via transform.Translate() in Bullet.cs's Update(), so it never needs Unity's physics engine to push it around, which is exactly what Kinematic is for. Dynamic + Gravity 0 happens to also fire the trigger, which is why it went unnoticed, but it's the odd one out for no reason: it's the only Rigidbody2D in this whole project that's Dynamic instead of Kinematic, and it would let outside physics (another Rigidbody colliding with it) push a Bullet off its straight line, which Kinematic correctly prevents.", { italics: true, color: "B00020" }),
  table(["Field", "What to assign"], [3200, 6160], [
    ["speed", "Default 6 is fine - unchanged from Lesson 3."],
    ["hitSound", "Your existing sfx_hit clip from Lesson 12/13."],
  ]),

  h1("Explosion (prefab)"),
  p("SpriteRenderer only, plus Explosion.cs. No Inspector fields on the script itself - it's fully self-contained (Lesson 13).", { italics: true, color: "555555" }),

  h1("Player"),
  p("Two separate AudioSource components are needed on this GameObject, not one - Player.cs's shoot sound is a one-shot .Play() triggered by firing, while PlayerMovement.cs's walkingBeep is a continuous loop started/stopped as the player moves. Trying to share one AudioSource between both will cause the shoot sound to cut off the walking beep (or vice versa). Add Component > Audio Source twice, and keep track of which is which when wiring the two scripts below.", { italics: true, color: "B00020" }),
  p("IMPORTANT - on BOTH AudioSource components, uncheck Play On Awake (it's checked by default whenever you add one). Player.cs and PlayerMovement.cs only ever call .Play() themselves when they actually want a sound to happen; if Play On Awake is left checked and that AudioSource already has a clip assigned (which it needs, for .Play() to have anything to play), Unity fires it the instant the scene loads - which is exactly what a \"shooting sound at startup, before you've even pressed anything\" turns out to be. On the shoot-sound AudioSource, also leave Loop unchecked; on the walking-beep one, check Loop (PlayerMovement.cs starts/stops it itself, but a non-looping clip would only ever play once per Play() call instead of continuing for as long as the player keeps moving).", { italics: true, color: "B00020" }),
  p("NEW - also add a Collider2D with Is Trigger checked, if Player doesn't already have one. Earlier lessons never needed this (nothing ever detected the Player directly), but (NEW) PowerUp.cs's OnTriggerEnter2D now needs a Collider2D on BOTH sides of the pair to fire at all - PowerUp having one isn't enough by itself. If you're still using the original smiley-face sprite, a CircleCollider2D fits it better than a Box; either works as long as Is Trigger is checked, so it doesn't start physically blocking enemies or bullets.", { italics: true, color: "B00020" }),
  h3("Player.cs"),
  table(["Field", "What to assign"], [3200, 6160], [
    ["bulletPrefab", "Drag the Bullet prefab here."],
    ["fireCooldownMax", "Default 0.2 - unchanged from Lesson 3."],
    ["bulletYOffset", "Default 0.7 - unchanged (spawns the bullet slightly above the player, not exactly on top of it)."],
    ["audioSrc", "Drag Player's FIRST AudioSource component here (the shoot-sound one). On that AudioSource itself (not a script field - there isn't one for this), set its own Audio Clip to your shoot sound effect, Play On Awake OFF, Loop OFF - see the note above."],
  ]),
  h3("PlayerMovement.cs"),
  table(["Field", "What to assign"], [3200, 6160], [
    ["spriteDefault / spriteLeft / spriteRight / spriteUp / spriteDown", "Your four directional sprites plus the idle sprite, from Lesson 2's setup."],
    ["sr", "Drag Player's SpriteRenderer component here."],
    ["walkingBeep", "Drag Player's SECOND AudioSource component here (the looping footstep one) - NOT the same one as Player.cs's audioSrc above. On that AudioSource itself, set its own Audio Clip to your footstep/walk sound, Play On Awake OFF, Loop ON - see the note above."],
    ["xBoundary / yBoundary", "Defaults 8 / 4.5 are fine - matches the existing play-area clamp, as long as Main Camera's Orthographic Size and the Game view's aspect ratio are set as described in the Scene Hierarchy section above. First-Run Test Plan fix (Test 23): the clamp now also subtracts the Player sprite's own half-width/half-height (read automatically from its SpriteRenderer at runtime) before comparing against these two values, so it's the sprite's OUTER edge that stops at the screen edge, not its center - previously the Player's center could reach exactly xBoundary/yBoundary, leaving half the sprite visibly hanging off-screen. Nothing to configure for this fix - it's automatic - but it's worth knowing xBoundary/yBoundary are no longer quite the same as \"how far the sprite's edge can travel\" the way they were before."],
  ]),

  h1("HUD"),
  table(["Field", "What to assign"], [3200, 6160], [
    ["scoreText / livesText / waveText", "Drag the Canvas's ScoreText / LivesText / WaveText UI Text objects here respectively."],
  ]),
  p("If your own project still has the old debug \"GameActive\" Text object under Canvas (visible in some earlier playtesting builds), it's safe to delete - HUD.cs no longer has a field for it, and it was never meant to ship.", { italics: true, color: "555555" }),

  new Paragraph({ pageBreakBefore: true, children: [] }),
  h1("NEW for Lesson 14's Stretch Features"),
  p("Everything below is new - none of it exists in a Lesson 13 project. Build these in roughly this order; each is independent of the others, so you can wire one, test it, then move to the next.", { italics: true, color: "555555" }),

  h2("1. Destructible Shields"),
  bullet("Create a new sprite GameObject (any simple rectangle/barrier sprite - a placeholder colored square works fine), add a BoxCollider2D with Is Trigger checked, and attach Shield.cs."),
  bullet("Also add a Rigidbody2D - Body Type: Kinematic. This is easy to miss since the Shield doesn't move: Unity only fires OnTriggerEnter2D when at least one side of the pair has a Rigidbody2D, and the Enemy prefab doesn't have one (it's only ever been the Bullet side of a trigger pair before now, and Bullet already carries its own Rigidbody2D). Without this, enemies pass straight through every shield with no reaction at all. Kinematic keeps the shield from falling or being pushed - it still only reacts because Shield.cs's own OnTriggerEnter2D code runs."),
  bullet("Duplicate it 2-3 times and place the copies in a row between the enemy spawn area and the Player, with some horizontal gap between them so they don't all block the same lane."),
  bullet("Name them something you can find later (Shield_1, Shield_2, Shield_3) - they're placed scene objects, not a prefab/spawner, so there's no automatic creation to debug if one looks wrong."),
  table(["Field", "What to assign"], [3200, 6160], [
    ["hitsRemaining", "Default 3 is fine - how many enemy hits a shield absorbs before it's destroyed."],
    ["spriteRenderer", "Drag the Shield's own SpriteRenderer here."],
    ["damageColors", "IMPORTANT - size this array to (hitsRemaining - 1), not hitsRemaining. With the default hitsRemaining = 3, set Size to 2 and fill in two colors (e.g. a yellow \"first hit\" color, then a red \"about to break\" color) - the shield's ORIGINAL color is what shows before any hit lands, so it doesn't need its own slot in this array. Sizing it to 3 instead still basically works, but the color in slot 0 is skipped over entirely (the math always lands on slot 1 or later) - so if you want every color you add to actually get used, size it to (hitsRemaining - 1)."],
  ]),

  h2("2. Power-Up"),
  bullet("Build a new prefab: a small pickup sprite with a BoxCollider2D (Is Trigger checked) and PowerUp.cs attached. Save it to your Prefabs folder as PowerUp."),
  bullet("Also add a Rigidbody2D to this prefab - Body Type: Kinematic. Same reason as the Shield above: neither PowerUp nor Player has one otherwise, so OnTriggerEnter2D never fires and the pickup can't be collected. Kinematic won't fight PowerUp.cs's own Translate()-based fall."),
  bullet("Create a new empty GameObject in the scene named PowerUpSpawner, and attach PowerUpSpawner.cs to it."),
  table(["Field", "What to assign"], [3200, 6160], [
    ["powerUpPrefab (on PowerUpSpawner)", "Drag the new PowerUp prefab here."],
    ["minInterval / maxInterval (on PowerUpSpawner)", "Defaults 8 / 15 (seconds) are fine - how often a power-up drops."],
    ["fallSpeed (on the PowerUp prefab itself)", "Default 1 is fine."],
  ]),
  p("No wiring needed on Player.cs for this - PowerUp.cs calls player.ActivateRapidFire(5f) directly once it detects the Player's tag, and that method already exists on Player.cs.", { italics: true, color: "555555" }),

  h2("3. Bonus Enemy"),
  p("No new GameObject or prefab at all - this one is pure code, already wired into EnemySpawner.cs (the last enemy slot on every even-numbered wave gets extra points, a gold tint, and spawns bonusSpawnDelay seconds after the rest of the row - see the EnemySpawner table above). Nothing to set up in the Inspector beyond that delay value. First-Run Test Plan fix: the gold tint only worked while the Enemy prefab's own flashSprite field was already assigned to a white (not colored) sprite - the base Enemy sprite is baked red, and SpriteRenderer.color can only multiply a sprite's existing pixels, never add missing ones, so a gold tint on a red-only sprite can never actually look gold. The code now reuses that same white sprite as the bonus enemy's base appearance, so if your Enemy prefab's flashSprite field isn't assigned (or points to a colored sprite instead of a white one), the bonus enemy will still read as the wrong color - worth double-checking if you see this.", { italics: true, color: "555555" }),

  h2("4. Formation-Marching Movement"),
  bullet("Create a new empty GameObject in the scene named FormationController, and attach FormationController.cs to it."),
  bullet("First-Run Test Plan fix - go back to GameManager and drag this new FormationController GameObject into GameManager's own formationController field (see the GameManager section above). Without this, Restart (R) won't undo the speed escalation below."),
  table(["Field", "What to assign"], [3200, 6160], [
    ["moveSpeed / speedRampPerEdge / stepDown / xBoundary", "Defaults (4.5 / 1.2 / 0.5 / 8) are fine to start - tune by feel once you see wave 2 running. moveSpeed's default has moved twice now (1.5 to 3 to 4.5, both times a fine-tuning pass found the starting march too slow to read as a threat - see Test 26 in the Test Plan), and speedRampPerEdge multiplies moveSpeed every time the formation hits an edge and steps down, so a wave that advances several times genuinely gets harder as it goes, not just side-to-side at one flat pace. Don't drop xBoundary below about 6.5: wave 2 spawns its 6 enemies spread across x = -5 to +5 already, so a smaller boundary (4, say) has enemies starting past the edge and stepping down every single frame from the moment the wave spawns - the formation will look like it's free-falling instead of marching. 6.5 is the bare minimum that avoids that outright, but only gives about a second of sideways travel before the first step down, which reads as a fast pass immediately followed by a hard drop; 8 gives a few extra seconds of real marching first and is the better starting point to tune from."],
    ["enemyHalfWidth", "NEW (First-Run Test Plan fix - same root cause as Test 23's Player boundary bug, newly noticed in the formation/bonus-enemy marching). Default 0.4 - subtracted from xBoundary before either edge check runs, so it's an enemy's OUTER edge that triggers the turn-around, not its center. Previously an enemy's center could reach xBoundary with its sprite already partway off the visible screen edge. If your enemy sprite is a different size than the reference project's, adjust this to roughly half the sprite's on-screen width in world units."],
    ["maxMoveSpeed", "NEW (fine-tuning fix). Default 7 - the ceiling moveSpeed can never escalate past, no matter how many edges the formation hits. Added specifically because raising the START without a cap also raises the speed a long wave eventually escalates TO, for the same number of step-downs (it's a straight multiply) - this decouples the two, so the start can come up to meet an already-good ceiling faster without pushing that ceiling higher too. If wave 2 ever feels like it escalates into something unplayable on a long run, lower this; if it never feels like it's escalating at all, raise it."],
    [">> If you set up FormationController BEFORE this fine-tuning pass", "Unity only applies a script's default value to a brand-new component - once moveSpeed (or any field) is already serialized in the Inspector from an earlier value, changing the number in the .cs file does NOT update it retroactively. If wave 2 still feels like the OLD slow start after pulling these changes, open the FormationController component's Inspector and check what Move Speed actually says - it may still read 1.5 or 3 from before. Either type the new value in by hand, or click the gear icon in the top-right of the component and choose Reset."],
    ["bonusSpeedMultiplier", "NEW (First-Run Test Plan fix, Test 38-40). Default 1.8 - how much faster the bonus enemy marches left-right than moveSpeed. It's NOT part of the regular formation's shared direction/edge-check/step-down cycle at all - once it spawns, it moves entirely on its own (its own direction, its own edge bounce), so it's never paused waiting on the rest of the group and never affects when THEY turn or step down either. Because it reaches its own edge about bonusSpeedMultiplier times as often as the regular group does, it also steps down (descends) that much more often - that's what lets it visibly overtake the regular row vertically over the course of a wave, not just outrun it side to side. Raise this if it isn't passing the row by roughly the midpoint of a typical wave; lower it if it's passing almost immediately."],
  ]),
  p("Nothing to wire on Enemy.cs or EnemySpawner - FormationController finds every live Enemy itself each frame and moves them as a group, and Enemy.cs already checks FormationController.formationModeActive on its own. The bonus enemy (First-Run Test Plan fix, Test 38-40) is the one exception: EnemySpawner.cs flags it Enemy.isBonus (after a short delay - see the EnemySpawner table above), and FormationController.cs reads that flag to move it entirely independently - its own direction (Enemy.bonusDirection), its own edge bounce, its own speed (bonusSpeedMultiplier) - rather than as part of the regular formation's shared direction/step-down cycle. Nothing to set up for that either, it's pure code.", { italics: true, color: "555555" }),

  h2("5. Title / Game-Over Screen"),
  p("No new GameObject - this is GameManager.cs's own OnGUI(), the same mechanism that already draws the win/lose banner. Nothing to set up beyond GameManager's gameStartSound field above. Just confirm GameManager itself is still in the scene and active.", { italics: true, color: "555555" }),

  h1("Known Gotchas"),
  bullet("If nothing spawns and the screen just sits on \"Press SPACE to begin your watch\" forever: confirm GameManager's own GameObject is active and that Unity's new Input System package is installed/enabled (Keyboard.current is part of the new Input System, not the legacy Input class) - this has been required since early lessons, but worth the first thing to check if the title screen seems unresponsive."),
  bullet("If the shoot sound silences the walking beep (or vice versa): you likely wired both Player.cs's audioSrc and PlayerMovement.cs's walkingBeep to the SAME AudioSource component. Add a second AudioSource and split them - see the Player section above."),
  bullet("If formation-marching enemies never appear: remember it's wave-PARITY-based (even waves only) - wave 1 is lane descent by design. Let a run reach wave 2 before concluding it's broken."),
  bullet("If wave 2's formation plummets to the bottom almost instantly instead of marching side to side: xBoundary on FormationController is too small for that wave's spawn spread - see the Formation-Marching section above."),
  bullet("If enemies pass straight through a shield with no reaction: the shield is missing its Rigidbody2D (Kinematic) - see the Shields section above."),
  bullet("If a shield's first damage color never seems to show up: check damageColors is sized to (hitsRemaining - 1), not hitsRemaining - see the Shields section above."),
  bullet("If a power-up falls through the Player without being collected: check both sides of the pair - PowerUp needs its Rigidbody2D (Kinematic), AND Player needs a Collider2D (Is Trigger checked) of its own - see the Power-Up and Player sections above."),
  bullet("If a wave gets stuck even though no enemies are visible on screen: this is the Lesson 10/11 stalemate bug resurfacing - something destroyed an enemy without telling GameManager. Shield.cs's own code already calls GameManager.RegisterKill(0) for this reason; if you've since customized any of the new scripts, make sure every path that destroys an enemy GameObject also calls a GameManager Register method."),
  bullet("If the bonus enemy shows up red instead of gold (and only flashes gold for an instant when it's destroyed): its base sprite is being tinted on top of the Enemy prefab's own baked-red sprite instead of the white one - see the Bonus Enemy section above. Confirm the Enemy prefab's Enemy.cs component has its flashSprite field assigned to a genuinely white/uncolored sprite."),
  bullet("If the Player, the marching formation, or the bonus enemy visibly hang partway off the edge of the screen: this is the Test 23 boundary-clamp fix - confirm you've pulled the latest PlayerMovement.cs/FormationController.cs (they now subtract the sprite's own half-width/half-height before comparing against xBoundary/yBoundary), and for enemies specifically, double-check enemyHalfWidth on FormationController roughly matches your actual enemy sprite's size - see the Formation-Marching section above."),
  bullet("If a wave (or the whole game) clears early with an enemy still visibly on screen: this has two separate known causes - a Bullet and a Shield reaching the same enemy in the same instant could each register their own kill on it (Bullet.cs and Shield.cs both guard against this with an other.enabled check now), OR a bonus enemy's delayed spawn (EnemySpawner.cs's SpawnBonusEnemy() Coroutine) surviving a wave change or restart and spawning an orphaned extra enemy into a wave that never counted it - see the next bullet."),
  bullet("If Wave 3 (or any later wave) starts with a Wave 2 enemy still visibly on screen: GameManager's wave-advance code now calls EnemySpawner.ClearEnemies() before spawning the next wave specifically to prevent this, and ClearEnemies() also cancels any still-pending bonus-enemy spawn so it can't fire late into the wrong wave. If you've customized GameManager.cs's Update() or EnemySpawner.cs, confirm both of those are still in place."),
  bullet("Shields reset themselves automatically on Restart (R) - GameManager.ResetGame() finds every Shield in the scene, including ones already used up, and restores each to its starting hitsRemaining, color, and visibility. Nothing to wire for this; it's built into Shield.cs's own ResetShield() method."),
  bullet("If you hear a shooting sound the instant the scene loads, before the title screen's even been dismissed: an AudioSource on Player still has Play On Awake checked. See the IMPORTANT note under Player above."),
  bullet("If the very Space press that starts (or restarts) the game also fires a bullet: this was a real bug, not a setup gap - fixed in Player.cs with a frame-count check against GameManager.startFrame. If you've hand-edited Player.cs's fire condition, make sure that check is still there."),
  bullet("If the title/win/lose text looks centered within its own box but not centered on the actual screen: this was a real bug, not a setup gap - GameManager.cs's OnGUI() used to draw into a fixed-width Rect starting at x = 10 instead of one that spans the full Screen.width. Fixed in this pass; nothing to set up."),
  bullet("If the title screen's text just pops in instead of fading like the win/lose text does: this was a real bug, not a setup gap - OnGUI() never applied the fade-in logic to the title screen, only to win/lose. Fixed in this pass with its own titleStartTime timer; nothing to set up."),
  bullet("If a fully-destroyed Shield never comes back after Restart, even though partially-damaged ones do: this was a real bug, not a setup gap - ResetGame()'s FindObjectsByType<Shield>() call was missing a required argument, which silently meant it only ever found ACTIVE shields. Fixed in this pass; nothing to set up."),
  bullet("If wave 2+'s formation keeps whatever speed it escalated to from the previous run instead of resetting on Restart: GameManager's new formationController field (see the GameManager section above) isn't assigned. Drag FormationController into it."),
  bullet("If the HUD (Score/Lives/Wave) is partly or fully off-screen, especially after changing Default Screen Width/Height or the Game view's aspect ratio: the Canvas's Canvas Scaler is set to Constant Pixel Size instead of Scale With Screen Size, or one of the three Text objects has a center anchor with a large manual offset instead of an anchor matching its actual corner - see the Canvas note in the Scene Hierarchy section above."),
  bullet("If you see Unity flag FindObjectsByType(...) as obsolete (CS0618) anywhere in your own code: you're likely on a newer Unity version than this pass was checked against - use the single-argument FindObjectsByType<T>(FindObjectsInactive) overload (no FindObjectsSortMode) instead. The Complete Codebase's GameManager.ResetGame() already uses this current form."),

  new Paragraph({ pageBreakBefore: true, children: [] }),
  h1("Fine-Tuning Reference"),
  p("Where every speed, timing, and difficulty-curve number in this project actually lives, and whether you change it in the Inspector or in the script. Inspector values are per-instance (a prefab's value applies to every copy unless overridden); code values apply everywhere at once and need a re-save/re-test, but there's nothing wrong with opening a script and changing a number - that's expected tuning, not \"serious\" editing.", { italics: true, color: "555555" }),
  table(["Value", "Where", "What it affects"], [2400, 2560, 4400], [
    ["Bullet.speed", "Inspector - Bullet prefab", "How fast shots travel up the screen."],
    ["Bullet.cs's flash duration (0.1f) and flash scale (1.3f)", "Code - Bullet.cs, Start()", "The brief yellow, slightly-enlarged muzzle-flash look right as a bullet spawns, fading back to normal after 0.1 seconds. Raise the 0.1 for a longer flash, or the 1.3 for a bigger one."],
    ["Player.fireCooldownMax", "Inspector - Player", "Time between shots. The power-up temporarily overrides this to 0.05 (hardcoded in Player.cs's RapidFireRoutine) - change that line if you want rapid-fire to feel different, not this field."],
    ["PlayerMovement's private speed field (3f)", "Code - PlayerMovement.cs", "Player's own movement speed. Not a [SerializeField], so it's not in the Inspector - edit the line directly."],
    ["Enemy.speed starting value (1.5f)", "Inspector - Enemy prefab", "Only matters for the very first enemy spawned before EnemySpawner overwrites it on every spawn - see the next row. Safe to ignore."],
    ["EnemySpawner's per-wave speed formula (1.5f + (wave-1)*0.5f)", "Code - EnemySpawner.cs, SpawnEnemies()", "The REAL enemy speed for every wave - this overwrites Enemy.speed right after each enemy spawns. Change the 1.5f (base) or 0.5f (per-wave increase) to adjust overall difficulty ramp."],
    ["Enemy.cs's Random.Range(0.75f, 1.3f) speed variation", "Code - Enemy.cs, Start()", "Multiplies the wave-based speed above by a random amount per enemy, so a wave isn't one perfectly uniform wall of movement. Lane descent only - skipped during formation mode, since a formation member's own speed field never gets read while FormationController is the one moving it. Widen or narrow the range to make waves feel more or less chaotic."],
    ["EnemySpawner's per-wave count formula (4 + wave)", "Code - EnemySpawner.cs, SpawnEnemies() and GameManager.cs (wave resets)", "How many enemies spawn each wave. This also drives the spawn-position spread (see FormationController's xBoundary note below) - widening it means xBoundary needs to grow too."],
    ["GameManager.totalWaves (3)", "Code - GameManager.cs", "A static field, so it won't appear in the Inspector even though it looks like a normal number - how many waves before the game is won."],
    ["FormationController.moveSpeed", "Inspector - FormationController", "The STARTING speed formation-mode enemies march side to side (wave 2, and any later even wave if you raise totalWaves). Climbs at runtime via speedRampPerEdge below - this Inspector value is only ever the starting point, not the speed late in a long wave."],
    ["FormationController.speedRampPerEdge", "Inspector - FormationController", "Multiplier applied to moveSpeed every time the formation hits an edge and steps down - how much faster each successive advance feels. 1.2 means each step-down is 20% faster than the one before it. GameManager.ResetGame() puts moveSpeed back to its starting value via FormationController.ResetFormation() - see the GameManager section above."],
    ["FormationController.stepDown", "Inspector - FormationController", "How far the whole formation drops each time it hits an edge."],
    ["FormationController.xBoundary", "Inspector - FormationController", "How wide the marching lane is. Must stay noticeably wider than that wave's spawn spread (half-width = 3 + wave) or the formation free-falls instead of marching - see the Formation-Marching section above for the full explanation. If you raise totalWaves past 3, re-check this for the new highest even wave."],
    ["Shield.hitsRemaining", "Inspector - each Shield instance", "How many enemy hits that particular shield absorbs before breaking. Can differ shield to shield since these are hand-placed, not a shared prefab."],
    ["PowerUp.fallSpeed", "Inspector - PowerUp prefab", "How fast a dropped power-up falls toward the Player."],
    ["PowerUpSpawner.minInterval / maxInterval", "Inspector - PowerUpSpawner", "How often a power-up drops (randomized between the two)."],
    ["PowerUp's rapid-fire duration (5f)", "Code - PowerUp.cs, OnTriggerEnter2D's ActivateRapidFire(5f) call", "How long the power-up's effect lasts after pickup."],
    ["EnemySpawner's score-variety range (Random.Range(5, 16))", "Code - EnemySpawner.cs, SpawnEnemies()", "Per-enemy point value for normal (non-bonus) kills - Lesson 9's Level 3 scoring variety."],
    ["OnGUI's fade-in duration (0.5f)", "Code - GameManager.cs, OnGUI()", "How long the title text AND the win/lose text each take to fade in - Lesson 10's Level 3 animation option, now applied to both (First-Run Test Plan fix - the title screen didn't used to fade at all)."],
  ]),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Complete Codebase - Unity Setup Guide") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("Unity_Setup_Guide.docx", buffer);
  console.log("done");
});
