const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun,
  AlignmentType, LevelFormat, HeadingLevel, ShadingType,
  Table, TableRow, TableCell, BorderStyle, WidthType, VerticalAlign,
} = require("docx");
const brand = require("./brand.js");

function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] }); }
function h2(text) { return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] }); }
function p(text, opts = {}) { return new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text, ...opts })] }); }
function hook(text) { return new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text, italics: true, color: brand.NAVY2, size: 24 })] }); }
function bullet(text, level = 0) { return new Paragraph({ numbering: { reference: "bullets", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }

const CONTENT_WIDTH = 9360;
function calloutBox(title, lines, opts = {}) {
  const fill = opts.fill || "F3F6FA";
  const edge = opts.edge || brand.NAVY2;
  const children = [new Paragraph({ spacing: { after: 80 }, children: [new TextRun({ text: title, bold: true, color: brand.NAVY })] })];
  lines.forEach((t, i) => {
    if (Array.isArray(t)) {
      // [label, body] pair - label bold, body normal, same line
      children.push(new Paragraph({ spacing: { after: i === lines.length - 1 ? 0 : 80 }, children: [
        new TextRun({ text: t[0] + " ", bold: true, size: 19, color: brand.NAVY2 }),
        new TextRun({ text: t[1], size: 19 }),
      ] }));
    } else {
      children.push(new Paragraph({ spacing: { after: i === lines.length - 1 ? 0 : 80 }, children: [new TextRun({ text: t, size: 19 })] }));
    }
  });
  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: [CONTENT_WIDTH],
    rows: [new TableRow({ children: [
      new TableCell({
        borders: {
          top: { style: BorderStyle.SINGLE, size: 2, color: "DDDDDD" },
          bottom: { style: BorderStyle.SINGLE, size: 2, color: "DDDDDD" },
          right: { style: BorderStyle.SINGLE, size: 2, color: "DDDDDD" },
          left: { style: BorderStyle.SINGLE, size: 18, color: edge },
        },
        width: { size: CONTENT_WIDTH, type: WidthType.DXA },
        shading: { fill, type: ShadingType.CLEAR },
        margins: { top: 140, bottom: 140, left: 200, right: 200 },
        verticalAlign: VerticalAlign.TOP,
        children,
      }),
    ] })],
  });
}
function bugBox(title, symptom, cause, fix, opts = {}) {
  return calloutBox(title, [
    ["Symptom:", symptom],
    ["Cause:", cause],
    ["Fix:", fix],
  ], opts);
}
function divider() {
  return new Paragraph({ spacing: { before: 100, after: 300 }, border: { bottom: { color: brand.GOLD, space: 4, style: "single", size: 6 } }, children: [] });
}
function passHeader(text) {
  return new Paragraph({ pageBreakBefore: true, heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] });
}

const numberingConfig = {
  config: [
    { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
  ]
};

const children = [
  ...brand.titleBlock("Unity Test History Report", "Kestrel Watch - Every Bug Found and Fixed During First-Run Testing"),

  hook("This is a factual record, not a hypothetical one: every bug below was actually found by actually playing the Unity build of Kestrel Watch against its own Manual Play Test Plan, across five separate passes. It's kept here partly as project history, and partly because the PATTERN across these passes - what kinds of things a first real playtest finds, and how fixing one bug sometimes causes a new one - is arguably more instructive to a student than any single bug's specific fix."),

  h1("How to Read This Report"),
  p("Kestrel Watch's code was written once, then handed to a real First-Run Test Plan pass - actually playing it, start to finish, against the Manual Play Test Plan's numbered checklist. That first pass is \"First-Pass\" below. Three more passes followed as the capstone evolved (an obsolete-API warning, a UI bug, a full bonus-enemy redesign, and a round of feel-based fine-tuning) - each one building on the last, each one its own record of something a human actually noticed while playing, not something caught by re-reading the code."),
  p("Every entry follows the same shape: what the symptom looked like in actual play, what in the code was actually causing it, and what the fix was. Where a fix went through multiple failed attempts before landing - the Third-Pass bonus-enemy redesign went through four - all of them are kept, because the failed attempts and why they failed are the more useful lesson.", { italics: true, color: "555555" }),

  passHeader("First Pass - The Original First-Run Review"),
  p("The first time Kestrel Watch was actually played against its own Test Plan, start to finish. Every bug below was findable only by playing - none of them would show up from reading the code in isolation."),

  bugBox("GameManager.cs - Destroyed shields never came back on Restart",
    "A shield reduced to 0 hits never reappeared after pressing R to restart, even though a partially-damaged shield reset fine.",
    "ResetGame()'s FindObjectsByType<Shield>() call was missing its FindObjectsInactive argument entirely, so it silently matched only ACTIVE objects in the scene - a depleted, deactivated Shield was invisible to it.",
    "Added the FindObjectsInactive.Include argument so the search also finds inactive (depleted) Shields and can reactivate them."),

  bugBox("GameManager.cs - Title screen and win/lose text misaligned, never faded in",
    "The title screen and the win/lose banner text sat off-center unless the screen was exactly 1420px wide, and appeared instantly with no fade.",
    "Every OnGUI() label used a hard-coded Rect(10, 10, 1400, 300) - GUIStyle.alignment=MiddleCenter only centers text INSIDE that fixed box, not the box itself on the real screen.",
    "Replaced the hard-coded Rect with one spanning Screen.width, and added a titleStartTime/winLoseStartTime-driven alpha fade on both the title and the win/lose banners."),

  bugBox("EnemySpawner.cs / Enemy.cs / FormationController.cs - Bonus enemy's speed boost was invisible",
    "The even-wave bonus enemy was supposed to move faster than the rest of the formation, but visibly moved at the exact same speed as every other enemy in the row.",
    "FormationController.cs moves every Enemy in a formation wave at one shared GROUP speed and never reads an individual Enemy's own speed field - the bonus enemy's +1 speed existed in code but had no way to express itself.",
    "Added an isBonus flag that exempts the bonus enemy from the group's shared movement (so it falls through to Enemy.cs's own per-enemy Update() instead) and gave it a visible Y-offset spawn position so it doesn't overlap the row while marching independently."),

  bugBox("FormationController.cs - Formation march read as too slow, with no escalation",
    "Wave 2's formation didn't read as an actual threat - it just slowly drifted.",
    "moveSpeed was a flat 1.5 with no mechanism to increase over time as the wave wore on.",
    "Raised the starting moveSpeed to 3, and added a speedRampPerEdge multiplier applied every time the formation reverses direction at a boundary, plus a ResetFormation() method (called from ResetGame()) so a restart doesn't carry over an escalated speed from the previous attempt."),

  bugBox("Inspector-only fixes (no code change)",
    "Bullet behaved inconsistently with every other Rigidbody2D in the project; the camera's edge-clamp math assumed a specific aspect ratio.",
    "Bullet's Rigidbody2D Body Type was left at Unity's default (Dynamic, Gravity Scale 0) instead of matching Shield/PowerUp's Kinematic; Main Camera's Orthographic Size/aspect weren't confirmed against PlayerMovement's xBoundary/yBoundary clamp values.",
    "Set Bullet's Body Type to Kinematic and added its \"Bullet\" tag for future-proofing; confirmed Main Camera at Orthographic Size 4.5 with the Game view locked to 16:9."),

  divider(),

  passHeader("Second Pass"),
  p("Two smaller fixes - one a compiler warning, one a UI bug - found in the normal course of continuing to build on the First-Pass code."),

  bugBox("GameManager.cs - Obsolete-API compiler warning (CS0618)",
    "The First-Pass fix's FindObjectsByType<Shield>(...) call compiled, but Unity flagged it with a CS0618 obsolete-API warning.",
    "The version first applied used the FindObjectsByType<Shield>(FindObjectsInactive.Include, FindObjectsSortMode.None) overload, which newer Unity versions have deprecated in favor of a shorter overload.",
    "Replaced it with FindObjectsByType<Shield>(FindObjectsInactive.Include) - functionally identical, no warning."),

  bugBox("Canvas (Inspector only) - HUD text partly or fully off-screen",
    "ScoreText, LivesText, and WaveText could end up partly or fully off the edge of the screen depending on resolution.",
    "Two compounding causes: the Canvas Scaler was left at Unity's default Constant Pixel Size (positions UI using raw pixel offsets correct only at one specific resolution); and each text object's Pivot still sat at Unity's default center (0.5, 0.5) even after its Anchor was moved to a screen corner - clicking an Anchor Preset alone does not move Pivot to match, so Pos X/Y no longer meant what it looked like it meant.",
    "Set the Canvas Scaler to Scale With Screen Size (Reference Resolution 1280x720, Match Width Or Height at 0.5), then fixed all three text objects' Pivot to match their Anchor (Shift+Alt-click the Anchor Preset sets both together) so their Pos X/Y values hold correctly at any resolution."),

  divider(),

  passHeader("Third Pass - Bonus Enemy Redesign"),
  p("This pass is the clearest example in the whole project of iterative, playtested design: the SAME feature (the bonus enemy's movement) was rewritten four times in a row, because each rewrite that fixed the reported problem introduced a different, new one. All four attempts are kept below - the final, working version is last, but the three failed attempts and exactly why they failed are the more valuable record for teaching purposes.", { italics: true, color: "555555" }),

  bugBox("Attempt 1 - isBonus exempted from the formation-moves-its-own-members guard",
    "The bonus enemy fell through to Enemy.cs's own lane-descent Update() and visibly traveled straight down the screen instead of marching side to side with the formation.",
    "Enemy.cs's guard read \"if (FormationController.formationModeActive && !isBonus) return;\" - isBonus enemies were deliberately routed around the formation's shared movement, but Enemy.cs's OWN movement is a straight vertical descent, not a side-to-side march.",
    "(Superseded by Attempt 4 below - folding the bonus enemy fully into FormationController's own Update(), with its own independent direction/speed, rather than routing it through Enemy.cs's unrelated descent logic.)",
    { fill: "FDECEC", edge: "B23A3A" }),

  bugBox("Attempt 2 - Excluded from the group's edge check, position clamped to stay behind the row",
    "If the bonus enemy ended up the only enemy left alive, it got stuck pinned against the screen boundary and never reversed direction again.",
    "The group's shared hitEdge flag was only ever set by checking the REGULAR formation members' positions - with every regular member dead, nothing could ever trigger hitEdge, so the bonus enemy (whose own direction depended on that shared flag) had no way to know it had reached an edge.",
    "(Superseded by Attempt 3 below.)",
    { fill: "FDECEC", edge: "B23A3A" }),

  bugBox("Attempt 3 - Folded fully into the group's shared direction/edge-check/step-down cycle",
    "The bonus enemy visibly paused its sideways motion and dropped straight down every time ANYONE in the formation reached an edge, including itself - far more often than the rest of the group, since it's the fast one. It read as repeatedly \"stopping,\" not as smoothly sweeping back and forth.",
    "Once folded into the group's single shared direction/stepDown cycle, the bonus enemy's own (faster) edge-reaching triggered the WHOLE group's step-down, not just its own - and the whole group's cycle also force-paused it on every regular-member edge hit.",
    "(Superseded by the final version below.)",
    { fill: "FDECEC", edge: "B23A3A" }),

  bugBox("Final version - Fully independent movement, spawned on a delay instead of a spatial offset",
    "(This is the version that shipped - see the three failed attempts above for what it had to avoid.)",
    "The real goal was never \"exempt the bonus enemy from the group\" OR \"fold it into the group\" - it needed its OWN direction (bonusDirection), its OWN edge check, and its OWN step-down, entirely separate from the regular formation's cycle, so it never depends on or blocks any other enemy to know when to reverse.",
    "Gave Enemy.cs a bonusDirection field read only by the bonus enemy; FormationController.Update() now branches per-enemy - isBonus enemies get their own independent direction/edge-check/step-down math, while regular members keep the original shared-group cycle. The \"starts behind the row\" effect that Attempt 2 tried to get via spatial offset + clamping is achieved instead with a simple spawn-time delay (bonusSpawnDelay, via a Coroutine) - no clamping, no shared state, nothing to get stuck on.",
    { fill: "EAF3EA", edge: "3A7D3A" }),

  bugBox("Bonus enemy showed red instead of gold (a separate bug, same feature)",
    "The bonus enemy's SpriteRenderer.color was being set to gold correctly in every version of the redesign above, but it displayed red the whole time it was alive - only flashing the correct gold for an instant when destroyed.",
    "SpriteRenderer.color MULTIPLIES a sprite's existing pixel colors; it cannot add a color channel that isn't present. The Enemy prefab's base sprite was baked red, so no tint value could ever produce gold - only the hit-flash sprite (already a plain white asset, swapped in for an instant on hit) could actually show an arbitrary tint.",
    "Reused that same white flashSprite asset as the bonus enemy's permanent base sprite (not just its hit-flash), so the gold tint has a neutral surface to multiply onto for its entire lifetime, not just its final instant."),

  bugBox("Wave transitions ending early with real enemies still on screen",
    "Destroying the bonus enemy sometimes ended a wave (and started the next one) while real enemies from the CURRENT wave were still visibly alive on screen - occasionally even triggering a win with enemies still present.",
    "Two compounding causes: GameManager's wave-advance code never called EnemySpawner.ClearEnemies() before spawning the next wave (only Restart did) - invisible in normal play, since by the time the counter reached 0 every enemy really was gone; BUT the bonus enemy's spawn is deliberately delayed by a Coroutine (see the final redesign above), and if a wave ended or the player restarted while that delay was still counting down, ClearEnemies() destroyed existing GameObjects but never canceled the pending Coroutine - it fired later anyway, spawning an ORPHANED bonus enemy into whatever wave was running by then, uncounted by that wave's own enemiesRemaining total.",
    "Added spawner.ClearEnemies() to the wave-advance path (not just Restart); gave EnemySpawner a tracked bonusCoroutine reference so ClearEnemies() can explicitly StopCoroutine() a still-pending bonus spawn along with every actual GameObject."),

  divider(),

  passHeader("Fourth Pass - Feel-Based Fine-Tuning"),
  p("The most recent pass, done entirely through actual play rather than by finding anything technically broken - these are judgment calls about how the game FEELS, which is its own category of testing distinct from the code-correctness bugs in every pass above."),

  bugBox("Shield regression - destroyed shield still doesn't come back on restart",
    "Reported again from actual play, after everything above was already fixed: a shield at 0 hits still never reappeared on Restart.",
    "Shield.cs's OnTriggerEnter2D() was calling Destroy(gameObject) once hitsRemaining reached 0, rather than gameObject.SetActive(false) - the whole reset design depends on a depleted shield being DEACTIVATED, not destroyed, so GameManager.ResetGame()'s FindObjectsByType<Shield>(FindObjectsInactive.Include) has nothing left to find once the GameObject itself is gone.",
    "Changed Destroy(gameObject) to gameObject.SetActive(false) in OnTriggerEnter2D(), consistent with the reset design ResetGame() already assumed."),

  bugBox("Formation speed fine-tuning - wave 2 read as too slow to start",
    "Wave 2's march read as too slow/too easy at the very start, even though the speed it eventually escalated to (after enough step-downs) felt right.",
    "moveSpeed's starting value and its escalation ceiling were the same knob - raising the start without anything else would raise the eventual ceiling by the same proportion (moveSpeed * speedRampPerEdge^N scales with the start for the same N), so the only way to fix the start without also overshooting the ceiling was to decouple them.",
    "Raised moveSpeed's starting value from 3 to 4.5, and added a separate maxMoveSpeed cap (7) so speedRampPerEdge's escalation can no longer exceed that ceiling no matter how high the start goes.",
    { fill: "FFF8E8", edge: brand.GOLD }),

  calloutBox("Inspector gotcha behind why this felt unfixed at first", [
    "Changing a [SerializeField]'s default value in the .cs file does NOT retroactively update a component instance that already exists in the scene with the OLD value serialized. Wave 2 still read as too slow even after an earlier numeric fix, because the FormationController component in the scene had been created BEFORE that fix - its Inspector field kept the original value regardless of what the script's new default said. The fix: type the new value into the Inspector field by hand, or use the component's gear-icon menu and choose Reset.",
  ], { fill: "FBEFD9", edge: brand.GOLD }),

  bugBox("EnemySpawner.cs merge artifact - wave ending early, score jumping by exactly 500",
    "A wave occasionally ended with real enemies still on screen, and the score jumped by an oddly specific 500 points.",
    "Not a bug in the reference material itself - a hand-applied-diff artifact. If the bonus-enemy-spawning block ends up INSIDE the enemy-spawning for-loop instead of once after it, it fires once per regular enemy instead of once per wave, stacking several duplicate, uncounted bonus enemies invisibly on top of each other. Killing a few of that stack (which looks like one gold enemy) drains enemiesRemaining to 0 early, and each extra duplicate killed adds another 50 points on top of the real score.",
    "Caught as a documentation/review note rather than a code fix: confirm the \"if (hasBonusEnemy) { ...StartCoroutine... }\" block appears exactly ONCE, after the for-loop's closing brace, not inside it."),

  divider(),

  passHeader("Fifth Pass"),
  p("Three findings from the most recent real playtest - two genuine code bugs sharing one root cause, and one case where the \"bug\" turned out to be the Test Plan's wording describing the wrong expected behavior, not the code being wrong."),

  bugBox("PlayerMovement.cs - Player sprite hangs halfway off the screen edge (Test 23)",
    "The Player could reach a point at each edge of the play area where roughly half its sprite was visibly off-screen, rather than stopping flush with the edge.",
    "The boundary clamp compared transform.position - the sprite's CENTER - directly against xBoundary/yBoundary. Clamping the center to the screen's exact half-width/half-height guarantees the center can sit exactly ON the edge, which by definition leaves half the sprite's own width/height hanging past it.",
    "Added halfWidth/halfHeight fields, read once from the sprite's own SpriteRenderer.bounds at Start(), and subtracted from the clamp range (-xBoundary + halfWidth to xBoundary - halfWidth, and the same for Y) - so it's the sprite's OUTER edge that stops at the screen edge, not its center.",
    { fill: "EAF3EA", edge: "3A7D3A" }),

  bugBox("FormationController.cs - Marching formation and bonus enemy go slightly off-screen (newly noticed)",
    "Both the regular marching formation and the independently-moving bonus enemy could be seen traveling slightly past the visible screen edge before turning around - a smaller, easier-to-miss version of the exact same symptom as the Player boundary bug above, not noticed until this pass specifically because the overshoot is only a fraction of a smaller enemy sprite's width rather than half the larger Player sprite's.",
    "Identical root cause to the Player bug: the edge check compared each enemy's transform.position.x - its center - directly against xBoundary, for both the regular group's shared edge check and the bonus enemy's own independent one.",
    "Added an enemyHalfWidth field and a derived edge = xBoundary - enemyHalfWidth value, used by both edge checks in place of xBoundary directly - the enemy's outer edge now triggers the turn-around, not its center.",
    { fill: "EAF3EA", edge: "3A7D3A" }),

  bugBox("Player.cs - \"Failed\" hold-to-fire test turned out to be correct behavior, wrongly described",
    "The Test Plan's Firing Rhythm test instructed holding Space down continuously and expected a steady stream of bullets - but the actual game only ever fires one bullet per individual key press, no matter how long Space is held.",
    "Not a code bug: Player.cs has always gated firing on Keyboard.current.spaceKey.wasPressedThisFrame (true only on the one frame a press happens, not for as long as it's held) - rapid-fire, continuous automatic fire while holding the key down was never the intended design, confirmed when this result was reviewed. The Test Plan's own wording was simply written assuming the wrong behavior.",
    "No code change. Rewrote the Firing Rhythm test's steps and expected results to describe the actual, intended behavior: one press produces exactly one bullet, holding the key down does NOT cause continuous fire, and pressing again before the cooldown clears does nothing."),

  divider(),

  h1("A Possible Lecture Angle"),
  p("This history is a genuinely clean, real-world worked example of several things worth teaching directly, using this project's own actual record rather than a hypothetical:"),
  bullet("Playtesting finds a different CATEGORY of bug than reading code does. None of the First-Pass bugs above - the missing FindObjectsInactive argument, the SpriteRenderer.color multiply behavior, the Pivot/Anchor mismatch - would necessarily jump out from a code review. Every one of them was only obvious once someone actually played the game and watched what happened."),
  bullet("A fix can cause a NEW bug, and that's normal, not a failure. The Third-Pass bonus-enemy redesign is the clearest example in the whole project: three different, reasonable-sounding fixes each solved the reported problem and each introduced a different new one, before the fourth version got it right by changing the actual APPROACH (full independence) rather than tweaking the previous attempt further."),
  bullet("Root-cause thinking versus symptom-patching. The Shield regression (Fourth Pass) and the SpriteRenderer.color bug (Third Pass) both look, on the surface, like they could be patched in several different places - but the actual fix in each case required understanding WHY the existing design worked the way it did (what ResetGame() depends on finding; how color multiplication works) rather than just making the visible symptom go away."),
  bullet("Some \"bugs\" aren't code bugs at all. The Fourth-Pass formation speed fine-tuning wasn't a mistake being corrected - it was a design judgment call, made by actually playing the game and feeling that something was off, with a genuine engineering tradeoff (decoupling the start value from the escalation ceiling) behind the fix."),
  bullet("Tooling gotchas are real, and worth naming explicitly. The [SerializeField] default-value Inspector gotcha cost real debugging time even after the \"real\" fix was already in the code - a useful, concrete example of why understanding your IDE/engine's own behavior matters as much as understanding your own code."),
  bullet("A failed test can mean the TEST was wrong, not the code. The Fifth-Pass Firing Rhythm result is the cleanest example in the whole project: the game behaved exactly as intended, and the Test Plan itself was written expecting the wrong thing. Worth teaching as its own explicit possibility, since a student who only ever considers \"the code must be wrong\" when a test fails will spend time hunting for a bug that was never there."),
  p("Whether or not this becomes a dedicated lecture, it's a reusable example bank: each bug above could stand alone as a short \"here's what broke, here's why, here's the fix\" case study, grouped by whichever lesson it best illustrates.", { italics: true, color: "555555" }),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Unity Test History Report") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("Unity_Test_History_Report.docx", buffer);
  console.log("done");
});
