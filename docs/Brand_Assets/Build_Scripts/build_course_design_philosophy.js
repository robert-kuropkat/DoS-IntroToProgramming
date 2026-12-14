const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, LevelFormat, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign, PageBreak,
} = require("docx");
const brand = require("./brand.js");

const CONTENT_WIDTH = 9360;
const border = { style: BorderStyle.SINGLE, size: 2, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };

function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] }); }
function h2(text) { return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] }); }
function h3(text) { return new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(text)] }); }
function p(text, opts = {}) { return new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text, ...opts })] }); }
function bullet(text, level = 0) { return new Paragraph({ numbering: { reference: "bullets", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }
function labelBullet(label, text) {
  return new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { after: 100 },
    children: [new TextRun({ text: label + ": ", bold: true }), new TextRun(text)] });
}
function headerCell(text, width) {
  return new TableCell({ borders, width: { size: width, type: WidthType.DXA },
    shading: { fill: brand.NAVY2, type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 120, right: 120 },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ children: [new TextRun({ text, bold: true, color: "FFFFFF", size: 20 })] })] });
}
function bodyCell(text, width, opts = {}) {
  return new TableCell({ borders, width: { size: width, type: WidthType.DXA },
    shading: { fill: opts.fill || "FFFFFF", type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 },
    verticalAlign: VerticalAlign.TOP,
    children: [new Paragraph({ children: [new TextRun({ text, size: 20, bold: !!opts.bold })] })] });
}
function simpleTable(headers, widths, rows) {
  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA }, columnWidths: widths,
    rows: [
      new TableRow({ tableHeader: true, children: headers.map((t, i) => headerCell(t, widths[i])) }),
      ...rows.map((row, ri) => new TableRow({
        children: row.map((t, i) => bodyCell(t, widths[i], { fill: ri % 2 ? "F3F6FA" : "FFFFFF", bold: i === 0 }))
      }))
    ]
  });
}
function spacer() { return new Paragraph({ spacing: { before: 200, after: 200 }, children: [] }); }
function pageBreak() { return new Paragraph({ pageBreakBefore: true, children: [] }); }

const numberingConfig = {
  config: [
    { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
  ]
};

const sdlcHeaders = ["SDLC Phase", "This Course's Document", "What It Answers"];
const sdlcWidths = [2200, 2600, 4560];
const sdlcRows = [
  ["Analysis", "Game Design Document (GDD)", "What is the game, and why does each feature exist?"],
  ["Design", "Technical Design Document (UML: Class, Activity, State)", "What pieces exist, what do they know about each other, and what happens step by step?"],
  ["Development", "The Code itself, written and run in the IDE", "How is the design actually built?"],
  ["Testing", "Manual Play Test Plan", "Does the built thing actually do what the design said it would?"],
  ["Deployment", "Build & Publish Guide", "How does this become something someone outside the project can run?"],
];

const bridgeHeaders = ["Introduced silently in Semester 1", "Where it shows up", "Proposed Semester 2 treatment"];
const bridgeWidths = [2800, 3200, 3360];
const bridgeRows = [
  ["State diagrams, lived before named", "Every State Diagram in the TDD (Overall Game, Shield, Fire Rate, Formation)", "Formal finite-state-machine vocabulary and notation, using the student's own Semester 1 diagrams as the worked example"],
  ["Refactoring as a reflex, not a lecture", "Simple-first solutions rebuilt as related features arrive (Lesson Production Standards Rule 6's Refinement and Style pass)", "Named refactoring moves and a vocabulary for \"code smells,\" applied to the student's own Semester 1 project"],
  ["Manager/Controller objects emerging from need", "GameManager and its siblings (Lesson Production Standards Rule 13)", "Formal architecture/design-pattern discussion - what a Manager pattern is called, where it does and doesn't fit"],
  ["OOP used without being named", "Encapsulation in the class diagram's +/- notation; separation of concerns in the GameManager/EnemySpawner split", "OOP principles taught explicitly and by name (see the working list below), anchored to code the student already wrote"],
  ["The five-document SDLC chain", "GDD -> TDD -> Code -> Test Plan -> Build Guide, every semester", "The SDLC named and taught directly as a discipline, likely alongside a first look at iterative/agile process"],
  ["Testing as an ongoing habit, not an event", "The GDD's tri-state checkbox; Lesson 27's Playtesting Workshop", "Already addressed - see the Semester 2 Addendum in Lesson Production Standards"],
  ["One canonical answer, everything else checked against it", "The Complete Codebase, diffed against lesson content and against a student's own repo", "Candidate: a first, light look at source control as the formal tool for exactly this idea - not yet decided"],
];

const oopHeaders = ["Principle", "Where a student has already seen it, without the name"];
const oopWidths = [2400, 6960];
const oopRows = [
  ["Encapsulation", "The class diagram's +/- notation on every field and method; \"private\" fields other scripts can't touch directly"],
  ["Separation of Concerns / Single Responsibility", "GameManager owns shared state; EnemySpawner only spawns; a Bullet only knows about being a bullet (Lesson Production Standards Rule 13)"],
  ["Composition over a sprawling single object", "The Complete Codebase as a whole: twelve small, focused scripts instead of one enormous one"],
  ["DRY (Don't Repeat Yourself)", "Lesson Production Standards Rule 6's Refinement and Style pass - reusing a value or a single method call instead of repeating it"],
  ["Consistent interfaces / naming across implementations", "Lesson Production Standards Rules 5, 11, and 12 - the same concept gets the same name and the same shape in every engine"],
  ["State as a first-class concept", "Every State Diagram - a thing's behavior depends on what state it's in, not just what just happened"],
];

const children = [
  ...brand.titleBlock("Course Design Philosophy & Framework", "The pedagogical foundation behind every lesson, document, and deliverable"),

  h1("Purpose"),
  p("Lesson_Production_Standards.docx is the mechanical rulebook: it governs how each week's materials get built - the three-level framework's mechanics, the five required outputs, file organization, branding. This document is one level up. It is the why beneath that how: the mission, the pedagogical bets this course is built on, and - most importantly - an explicit account of the concepts this course teaches silently, so that the connections between the GDD, the TDD, the Code, the Test Plan, the Build Guide, the three-level matrix, and Semester 2 are on paper even though a student is never sitting through a lecture about any of this directly."),
  p("It exists for three reasons: to keep the book manuscript and the live course aligned to the same underlying philosophy rather than improvised per-document; to give Semester 2 planning a foundation to build on rather than a blank page; and to make the course's internal consistency - real, but mostly invisible day to day - checkable, so that someone who digs deeper than a given week's handout finds the groundwork already there."),

  h1("Mission"),
  p("This is a beginner-level, year-long programming course for a homeschool co-op, aligned to the IGDA Game Education SIG's curriculum framework and built around fifteen weekly 2-hour sessions per semester, two semesters, thirty meetings total. Its subject is learning to code. Every other outcome - a playable game, a filled-out Game Design Document, a UML diagram, a passed Test Plan - is real and is produced to a genuine, usable standard, but is a byproduct of that subject, not the goal itself."),

  h1("Who This Course Is For"),
  bullet("Middle and high school students in the same room, the same lesson, the same week - with room built in for different depth and maturity, not a lesson plan written for one age and stretched to fit the other."),
  bullet("A homeschool co-op's actual rhythm: one 2-hour block a week (roughly 1 hour lecture, 1 hour lab), with home practice expected between sessions, and no institutional grading infrastructure behind any of it."),
  p("These two facts - a mixed-age room and a co-op's pacing reality - are the direct cause of several structural choices below (the three-level matrix, the stretch goals, the standing permission to go back and finish an earlier lesson's skipped level), not background color. Where a structural choice below seems like a stylistic preference, check here first - it's usually load-bearing."),

  h1("Pillar 1: Learning to Code Is the Goal; the Game Is the Byproduct"),
  p("Every decision in this course is tested against one question: does this help a student get better at programming? A feature, a stretch goal, or a polish pass earns its place in a lesson because of what it teaches about code - sequencing, state, loops, collision logic, shared state, refactoring - not because it makes the capstone game more impressive on its own. The semester produces a real, playable game because building toward something real is what makes the programming concepts stick, not because a finished game was ever the target students are graded against."),

  h1("Pillar 2: Simplest Solution First, Refactor as Features Grow"),
  p("New material is always introduced as the simplest version that actually works - a bolted-on variable, a condition checked in the nearest convenient place - and then deliberately rebuilt once a related feature makes the simple version strained. This is not sloppiness tolerated for time's sake; it is the lesson. Lesson Production Standards Rule 13 is the concrete proof case: GameManager was not designed into existence on a whiteboard - it emerged because Lesson 6 needed shared state and every engine except Unity had bolted that counter onto whatever object was nearest, which was caught, named as a real architectural habit worth teaching on purpose, and retrofitted. A student who lives through that sequence - working, then straining, then refactored - understands why the pattern exists in a way that starting with the finished pattern never teaches."),

  h1("Pillar 3: Advanced Concepts, Taught Silently"),
  p("A running list of the ideas this course is actually teaching underneath its lesson-by-lesson surface, deliberately never turned into their own lecture during Semester 1 - naming them too early would derail the basic-skills focus Pillar 1 protects. Each one is still real, still checkable, and still meant to resurface by name once students have lived experience to hang the name on (see the Semester 2 bridge table further down)."),

  h2("Refactoring"),
  p("Taught as a reflex (Pillar 2), not a term. Students experience \"this used to be enough, now it isn't, let's fix the shape of it\" repeatedly before Semester 2 ever uses the word refactoring."),

  h2("Manager and Controller Objects"),
  p("GameManager, and the general pattern of a dedicated object owning shared state that other objects only report to, is standing course policy under Lesson Production Standards Rule 13 - introduced because a real need appeared, not announced in advance as a pattern to memorize."),

  h2("The Software Development Life Cycle"),
  p("Every capstone project runs the same five-phase chain, each phase producing one of this course's real documents:"),
  simpleTable(sdlcHeaders, sdlcWidths, sdlcRows),
  spacer(),
  p("Students fill out a GDD, read a TDD, write code, run a Test Plan, and build an executable all year without ever being told \"this is the SDLC\" - the chain is lived before it's named."),

  h2("UML"),
  p("Class, Activity, and State diagrams are deliberately deferred until students have enough vocabulary for one to mean something (Lesson Production Standards, Diagrams section), then used with increasing weight across the year, culminating in the end-of-semester Technical Design Document's full Class Diagram and matched Activity/State set."),

  h2("Object-Oriented Design Principles"),
  p("This list has not been formally confirmed yet and should be treated as a working draft - flagged here specifically because it needs a deliberate pass, not because it's settled. A first candidate list, matched to where a student has already brushed against each idea without the name:"),
  simpleTable(oopHeaders, oopWidths, oopRows),
  spacer(),

  h2("Reference Fidelity"),
  p("The mechanism that actually keeps this course's many documents, lessons, and engines from drifting apart is Lesson_Production_Standards.docx itself plus the Complete Codebase: one canonical implementation per engine, with every lesson's code, every diagram, and every Test Plan section checked against it, and drift treated as a bug to fix rather than a documentation nuance to footnote. The repeated drift-scan and diff-against-student-repo work this semester is this principle in practice, not a one-off cleanup task."),

  h2("Documentation Accessibility"),
  p("Every student-facing document is written assuming no prior familiarity with the tool it's describing - name the exact menu, the exact window, how to open it if it isn't already open. This was corrected explicitly in the Unity Manual Play Test Plan this session (\"Check in the IDE Console window and include how to display the console if it is not already open\") and should be read as a general writing standard for every Setup Guide, Build Guide, and Test Plan going forward, in every engine, not a one-time fix to that one document."),

  h1("Pillar 4: Multi-Engine, Multi-Language, Multi-Paradigm as Pedagogy"),
  p("Supporting many engines is not primarily a coverage strategy for reaching more students' existing interests, though it does that too. The actual pedagogical bet is that letting a student choose their own engine, language, and coding style - scripted, visual, or block - gives them ownership of the path, and that programming concepts taught once, well, transfer across however many different surfaces a student later needs them to."),
  bullet("Where a real certification path exists for a supported engine - Unity Learn's pathways are the current concrete example - this course is built so that a student following it start to finish could complete that actual certification, not just \"touch on similar material.\""),
  bullet("None of this works without consistency: Lesson Production Standards Rules 5, 11, 12, and 13 exist specifically so the same concept gets the same name and the same shape across every engine, which is what lets a student in one engine actually help a classmate in a different one - observed happening this term, and treated as a load-bearing reason the multi-engine structure works as one shared class rather than several parallel ones."),

  h1("Pillar 5: Three Levels of Accomplishment"),
  p("This course replaces a numeric grading rubric - senseless in a co-op setting - with three levels, mapped deliberately to an industry production milestone so the exercise carries real-world weight instead of reading as an arbitrary school tier: Level 1 (Minimal Viable Product), Level 2 (Beta/Complete), Level 3 (Production-Ready/Refined), plus open-ended stretch goals beyond Level 3. Level 2 is the baseline target for a given week; Level 1 is always a complete, legitimate finish that lets a student move on without being behind; stretch goals and backfilling an earlier lesson's skipped level are both explicitly encouraged. The full mechanical definition, the ground rules for applying it, and the worked Lesson 2 example all live in Lesson_Production_Standards.docx, Rule 1 - this section states the why, that document states the how."),

  h1("Pillar 6: The End-of-Semester Package as a Two-Stage Scaffold"),
  p("Each semester's capstone deliverable bundles a complete Game Design Document, Technical Design Document, full Code, Manual Test Plan, and Build Guide - the same five SDLC documents every lesson has been building toward, now fully fleshed out for the whole project. This package is deliberately complete but not perfect: well-organized, consistent, and correct, but not yet refactored toward the \"proper,\" fully idiomatic design a working professional would eventually reach for. That gap is intentional and is the second stage of the scaffold."),
  bullet("Stage One: the complete package lets a student who's behind, or who wants a known-good reference, finish or extend their own project using real, working material instead of starting from nothing."),
  bullet("Stage Two: the gap between \"complete and well-organized\" and \"properly, idiomatically designed\" is exactly where Pillar 3's silent concepts - now with names, once Semester 2 has introduced them - give a student somewhere to go next on their own time."),
  bullet("The expectation is not that students copy-paste from this package. By the end of a semester spent making their own choices lesson by lesson, their own project should already have diverged enough from the reference that the package functions as a map and a check, not a source to lift from."),

  h1("Documentation's Second Job"),
  p("Everything built for the live cohort also has to stand alone as book content, readable by someone who was never in the room. That dual requirement is the real reason behind the Documentation Accessibility principle above - a document that assumes a student already knows where the Console window is also fails a book reader who's never opened the IDE at all. Keeping this course's documents book-ready as they're built, rather than rewriting them for publication later, is itself a design decision, not a side effect."),

  h1("Looking to Semester 2"),
  p("Semester 1's job is to make every row below true in practice before Semester 2 ever says its name out loud. This table is a first draft of that bridge, not a finished curriculum - it exists so Semester 2 planning starts from an explicit map instead of a blank page."),
  simpleTable(bridgeHeaders, bridgeWidths, bridgeRows),
  spacer(),

  h1("Open Items"),
  bullet("The Object-Oriented Design Principles list above needs a deliberate confirmation pass - it is a first draft, assembled by pattern-matching against what students have already brushed against, not an agreed-upon final list."),
  bullet("The Semester 2 bridge table above is a first proposal, not a committed plan - particularly the source-control candidate row, which is a new idea raised while writing this document and not yet decided."),
  bullet("This document itself should be revisited once Semester 1 has actually run with real students and its claims can be checked against what they actually experienced, the same way Lesson_Production_Standards.docx was revised after Lessons 1 and 2 were built."),

  h1("Relationship to Other Documents"),
  labelBullet("Lesson_Production_Standards.docx", "the mechanical rulebook this document's pillars justify - read that one for exactly how a lesson gets built; read this one for why it's built that way."),
  labelBullet("Book_Notes_and_ToDo.docx", "tracks specific, in-progress book-alignment and retrofit items; this document is the philosophy those items are being aligned toward."),
  labelBullet("AI_Development_Case_Study.docx and AI_Development_Production_Log.docx", "the meta-layer documenting how this course itself was built with AI assistance - a separate deliverable from the student-facing course content this document governs."),

  h1("Revision Note"),
  p("This is a living document, following the same convention as Lesson_Production_Standards.docx: when the mission, a pillar, or the Semester 2 bridge map needs adjusting once real lessons are in front of real students, update this document first, then bring other documents into line with it - don't let a change live only in whichever document happened to prompt it."),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Course Design Philosophy & Framework") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("Course_Design_Philosophy.docx", buffer);
  console.log("done");
});
