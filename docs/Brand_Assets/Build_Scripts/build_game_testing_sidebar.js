const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun,
  AlignmentType, LevelFormat, HeadingLevel, ShadingType,
} = require("docx");
const brand = require("./brand.js");

function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] }); }
function h2(text) { return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] }); }
function h3(text) { return new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(text)] }); }
function p(text, opts = {}) { return new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text, ...opts })] }); }
function hook(text) { return new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text, italics: true, color: brand.NAVY2, size: 24 })] }); }
function bullet(text, level = 0) { return new Paragraph({ numbering: { reference: "bullets", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }
function numBullet(text, level = 0) { return new Paragraph({ numbering: { reference: "numbers", level }, spacing: { after: 100 }, children: [new TextRun(text)] }); }
function labelBullet(label, text) {
  return new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { after: 60 },
    children: [new TextRun({ text: label + ": ", bold: true }), new TextRun(text)] });
}
function divider() {
  return new Paragraph({ spacing: { before: 100, after: 300 }, border: { bottom: { color: brand.GOLD, space: 4, style: "single", size: 6 } }, children: [] });
}
function warnBox(text) {
  return new Paragraph({
    spacing: { after: 200, before: 80 }, indent: { left: 180, right: 180 },
    shading: { fill: "FBEFD9", type: ShadingType.CLEAR },
    border: { left: { color: brand.GOLD, space: 8, style: "single", size: 18 } },
    children: [new TextRun({ text: "⚠ " + text, bold: false, color: "6B4E10" })],
  });
}
// A callout needs several Paragraphs sharing one left border/shading, which a
// single Paragraph can't do - use a one-cell, borderless-looking Table instead.
const { Table, TableRow, TableCell, BorderStyle, WidthType, VerticalAlign } = require("docx");
const CONTENT_WIDTH = 9360;
function calloutBox(title, lines, opts = {}) {
  const fill = opts.fill || "F3F6FA";
  const edge = opts.edge || brand.NAVY2;
  const children = [new Paragraph({ spacing: { after: 80 }, children: [new TextRun({ text: title, bold: true, color: brand.NAVY })] })];
  lines.forEach((t, i) => children.push(new Paragraph({ spacing: { after: i === lines.length - 1 ? 0 : 60 }, children: [new TextRun({ text: t, size: 20 })] })));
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
function spacer() { return new Paragraph({ spacing: { after: 200 }, children: [] }); }

const numberingConfig = {
  config: [
    { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
    { reference: "numbers", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
  ]
};

const children = [
  ...brand.titleBlock("Game Testing Sidebar", "Why We Test: What the Capstone's First Run Actually Taught Us"),

  hook("A test plan's job isn't just to catch bugs. It's to find out everything about a project that hasn't been proven yet - including the test plan itself."),
  p("This sidebar uses the Semester 1 Capstone's own \"First Run\" - the very first time the Unity Manual Play Test Plan was worked top to bottom, for real, against a finished project - as a worked example. Every item below is a real thing that First Run actually turned up, organized into four layers of what a test pass is really checking. Most students (and most professional teams) expect testing to mean layer one. The other three are just as real, and this is the proof."),

  h1("The Four Layers of What You're Actually Testing"),
  p("Every time you sit down and run a test plan for real, you're simultaneously testing four different things, whether you planned to or not. None of them are optional - they just show up whether you're looking for them or not.", { italics: true, color: "555555" }),

  h2("1. Is the Code Correct?"),
  p("This is the layer everyone expects: does the game actually do what it was designed to do? Press Space, does a bullet fire? Hit an enemy, does it die? This layer produces the most familiar kind of result - a checkbox that should be Pass, comes back Fail, and points at a specific line of code."),
  calloutBox("From the First Run:", [
    "Test 33 (Restart Restores Shields) failed for any Shield that had been fully destroyed, not just damaged ones. The cause: GameManager.ResetGame()'s call to find every Shield in the scene was missing a required argument, so it silently only ever found the ACTIVE ones - a real code bug, invisible until someone actually broke a shield completely and then tried to restart.",
    "Tests 38-40 (Bonus Enemy) showed the gold enemy scoring correctly but not visibly moving any faster than the rest of its wave. The cause: FormationController.cs moves every enemy in a formation wave at one shared group speed, so an individual enemy's own (boosted) speed field was never actually being read during a formation wave - the bonus enemy's extra speed existed in the code but could never be seen.",
    "Test 54 (Title/Game-Over Screen) showed the title screen popping in instantly while the win/lose banners faded in gracefully. The cause: the fade-in logic had only ever been written for the win/lose case; the title screen used the exact same drawing call but never got the same treatment.",
  ]),
  p("All three were real, straightforward code fixes - and all three were genuinely invisible just from reading the code. It took someone actually running the test that exercises that exact path to surface them. That's this layer's whole job."),

  h2("2. Are the Tests Themselves Any Good?"),
  p("A test plan is itself a piece of the project, and it can be wrong in its own ways - unclear, untestable, missing a case entirely, or testing for the wrong thing. A good First Run doesn't just fail tests; it rewrites some of them."),
  calloutBox("From the First Run:", [
    "Test 4 checked the Enemy and Player prefabs' tags but never the Bullet prefab's - an honest gap, not a bug, that only became obvious once someone was deliberately checking every prefab the same way.",
    "Tests 13 and 14 both referred to \"the script\" on an object that actually carries two differently-named scripts (Player.cs and PlayerMovement.cs) - technically correct, but an easy way for a tester to end up looking at the wrong one. The fix wasn't a code change at all; it was rewording the test to say so explicitly.",
    "Test 33 told the tester to confirm a Shield's Lives value without ever explaining HOW to actually see a live field value mid-game (pause, select the object, read the Inspector) - a real technique that the original test plan simply assumed the tester already knew.",
    "Section 7 (Formation Marching) had no test at all for what happens to the formation's march when an enemy is shot out of the middle of it - a genuine coverage gap, not a wrong test but a missing one.",
  ]),
  p("Every one of those became a permanent, structural change to the Test Plan itself: a Test Title line and compact iconography (▶ IDE ONLY, ↻ REGRESSION, ◎ 2 TESTERS, ◆ FAST) so a test's purpose is visible at a glance, an N/A option for tests that only make sense in one of the two ways this plan gets run, a whole new Testing Techniques section up front, and a brand-new test in Section 7. None of that touched a single line of game code - it made the TEST PLAN itself correct."),

  h2("3. Is the Design Actually Good?"),
  p("This is the layer that's easy to miss entirely, because nothing about it shows up as a Fail. The code can do exactly what it was designed to do, every single time, and the design can still be bad. First Run is frequently the first time anyone has played the finished game start to finish with no code left to write - which makes it the first real chance to notice that a working feature doesn't actually feel right."),
  calloutBox("The Wave 2 Story:", [
    "Wave 2's enemies march together in a formation instead of descending individually like Waves 1 and 3 - and that formation worked exactly as designed. It stepped down at the edges, it reversed direction, nothing was broken.",
    "But the formation's march speed was tuned so low that Wave 2 was EASIER than Wave 1, not harder - the opposite of what a second wave should ever feel like. Nothing failed a checkbox. The code was correct. The design was the problem.",
    "The fix wasn't a bug fix - it was a design change: the formation's starting speed was raised, and it now speeds up a little every time it steps down, so a long Wave 2 gets harder as it goes instead of holding one flat (too slow) pace the whole time.",
  ]),
  p("This is the one layer where \"everything passed\" is not the same thing as \"this is good.\" A Test Plan can only tell you the game does what it was designed to do - it takes an actual human playing the actual finished thing to notice that what it was designed to do wasn't good enough. When that happens, the right response isn't to quietly accept it because the code \"technically works\" - it's to push back on the feature or the design itself, the same way you'd push back on a bug, and then go fix the design."),

  h2("4. Is OUR Process Actually Good?"),
  p("The last layer isn't about the game at all - it's about how the studio works. Especially as a new studio still figuring out its own habits, a First Run is the first real rehearsal of the whole pipeline, not just the finished product."),
  calloutBox("From the First Run:", [
    "The original plan assumed it would run twice - once in the Editor, once against a standalone Build - with the Build pass being a subset of the Editor pass. In practice, a large fraction of Section 0's checks (Inspector field values, Tag dropdowns, prefab setup) have no standalone-Build equivalent at all - there's no Inspector in a Build. Rather than maintain two plans where one is just a trimmed copy of the other, the plan now marks IDE-only tests directly and runs as ONE plan either way, with N/A standing in for Pass on anything that genuinely doesn't apply to a Build run.",
    "Several individually-correct tests turned out to be genuinely hard to execute reliably on the first attempt - things that happen in a fraction of a second, or that need a value confirmed in the Inspector while the game keeps running. That produced a new Testing Techniques section: pause-and-inspect, one-thing-at-a-time restarts, asking for a second pair of eyes, and temporarily slowing a value down in the Inspector to make a fast behavior easier to observe.",
    "First Run is also the first point where Design, Development, Testing, and Build all had to connect as one real pipeline instead of four separate activities - a design decision (Wave 2's pacing) fed back from a Testing session into a Development change, which then needs to flow back out through Testing again before it ever reaches a Build.",
  ]),
  p("None of this is a knock on the plan or the process - it's exactly what a First Run is FOR. A studio that never revises its own test plan, or never notices friction in its own workflow, isn't doing better work; it's just not looking as closely."),

  divider(),

  h1("The Pipeline This Feeds"),
  p("Every layer above eventually flows through the same five stages this course already maps the Software Development Life Cycle onto: Design (GDD) -> Development (TDD, then Code/IDE) -> Testing (this Test Plan) -> Build -> Store. The useful thing to notice is that the arrow isn't one-directional. Layer 1 findings flow forward into Build once fixed. Layer 2 findings flow back into the Test Plan itself. Layer 3 findings flow all the way back into Design - a Testing session is allowed to send work back upstream, not just downstream.", { italics: true, color: "555555" }),
  warnBox("A test plan that only ever produces Pass/Fail on code is only doing one quarter of its job. If a First Run doesn't also produce at least one Test Plan correction and at least one honest \"this works, but it's not good\" moment, look again - those two things are almost always there, just easy to pass over."),

  h1("How to Use This on Your Own Project"),
  numBullet("Run your own First Run expecting all four layers, not just layer 1. Keep the Tester Comments box honest even when the checkbox says Pass - \"this passed, but it felt too easy\" is exactly the kind of note that matters."),
  numBullet("When a test is confusing, hard to execute, or missing, fix the TEST, not just your patience with it. A test plan that's hard to run wrong is a liability for every future run, not just this one."),
  numBullet("When something works exactly as designed and still doesn't feel right, say so in the same place you'd log a bug. \"Works as designed, but the design is wrong\" is a legitimate, nameable finding - it isn't a lesser kind of bug report, it's a different kind that only a real playtest can produce."),
  numBullet("Notice your own process while you're in it. If something about running the plan itself was awkward, confusing, or ambiguous about where a step belongs (Editor vs. Build, for instance), that's worth fixing in the plan's format, the same way a bug is worth fixing in the code."),

  h1("Relationship to Other Documents"),
  bullet("Unity_Manual_Play_Test_Plan.docx - the actual plan this sidebar is drawn from; its Testing Techniques section and iconography are the direct, permanent result of layer 2 above."),
  bullet("Unity_Complete_Codebase.docx - carries every layer-1 fix from this First Run, each one flagged in its own code comments as a First-Run Test Plan fix so it stays traceable to the test that found it."),
  bullet("Semester_01_Capstone_GDD.docx / Unity_Technical_Design_Document.docx - where a layer-3 design change (Wave 2's pacing) ultimately has to be reflected, since the Test Plan isn't the place that owns design intent."),
  bullet("Course_Design_Philosophy.docx - names the SDLC stage this whole sidebar lives inside (Testing) and the course's broader point that testing is an ongoing habit, not a single gate at the end - see its Semester 2 Addendum."),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Game Testing Sidebar") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("Game_Testing_Sidebar.docx", buffer);
  console.log("done");
});
