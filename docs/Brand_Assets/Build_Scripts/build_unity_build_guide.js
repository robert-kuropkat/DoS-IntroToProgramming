const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, ShadingType, Table, TableRow, TableCell, BorderStyle, WidthType, VerticalAlign, LevelFormat } = require("docx");
const brand = require("./brand.js");

function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] }); }
function h2(text) { return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] }); }
function h3(text) { return new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(text)] }); }
function p(text, opts = {}) { return new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text, ...opts })] }); }
function bullet(text, level = 0) { return new Paragraph({ numbering: { reference: "bullets", level }, spacing: { after: 60 }, children: [new TextRun(text)] }); }
function numbered(text, level = 0) { return new Paragraph({ numbering: { reference: "steps", level }, spacing: { after: 80 }, children: [new TextRun(text)] }); }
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
      new TableRow({ tableHeader: true, cantSplit: true, children: headers.map((t, i) => headerCell(t, widths[i])) }),
      ...rows.map((row, ri) => new TableRow({
        cantSplit: true,
        children: row.map((t, i) => bodyCell(t, widths[i], { fill: ri % 2 ? "F3F6FA" : "FFFFFF", mono: i === 1 }))
      }))
    ]
  });
}

const numberingConfig = { config: [
  { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
  { reference: "steps", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
]};

const children = [
  ...brand.titleBlock("Unity (C#) - Build & Publish Guide", "Turning the Editor project into a standalone Kestrel Watch executable"),
  p("This guide walks through producing a double-click-able Windows build of Kestrel Watch straight out of the Unity Editor - no code changes required. Do this after the project passes every in-Editor Play Test section; a bug that shows up in Play mode will still be there in the standalone build, so there's nothing to gain by building early and the build step takes several minutes each time.", { italics: true, color: "555555" }),

  h1("0. Before You Build"),
  bullet("Run through the WHOLE Manual Play Test Plan in the Editor first (Play mode), Sections 0-11 - it's one combined plan now, not a separate Editor-only checklist (see the Test Plan's own intro and its ▶ IDE ONLY badge). Don't build until it passes - a standalone build is slower to test than Play mode (every change means a full rebuild, not just pressing Play again), so catch what you can catch early."),
  bullet("Open the Console window (Window > General > Console) and make sure it's clear of errors (red) before building. Warnings (yellow) won't block a build but should already be at zero per the earlier compiler-warning cleanup."),
  bullet("Save the scene (Ctrl/Cmd+S) and the project (File > Save Project) immediately before building, so the build matches exactly what you just tested."),

  h1("1. Player Settings"),
  p("Player Settings controls everything about how the finished .exe identifies and presents itself - window title, taskbar icon, folder names it creates. Open it from Edit > Project Settings > Player (or File > Build Settings > Player Settings... from the Build Settings window covered in Section 2)."),
  table(["Field", "Set it to", "Why"], [2400, 2800, 4160], [
    ["Company Name", "Doers of Stuff", "Used to name the folder Unity creates for save data (not used by this game, but still set it - an empty Company Name produces an awkward default folder name)."],
    ["Product Name", "Kestrel Watch", "This is the window title bar text and the .exe's file name - matches the in-game title screen."],
    ["Default Icon", "Optional - default Unity icon is fine", "A custom icon needs a square .png (1024x1024 is safe) dragged into this field under Icon > Default Icon. Not required for Code Complete."],
    ["Resolution and Presentation > Fullscreen Mode", "Windowed", "Easier to test and to Alt+Tab out of during development. Fullscreen-related options (Borderless, Exclusive) are fine to explore later but aren't required."],
    ["Resolution and Presentation > Default Screen Width/Height", "1280 x 720 (or whatever you've been testing in the Game view)", "Sets the window size the game opens at."],
    ["Resolution and Presentation > Resizable Window", "Checked", "Lets a player resize the window; the game doesn't depend on a fixed resolution since the Player's movement is clamped by camera bounds, not hardcoded pixel values."],
  ]),
  p("Company Name and Product Name have not been set yet on a fresh project (Unity's defaults are \"DefaultCompany\" and the project's folder name) - this is the first time this project needs them, so set both now.", { italics: true, color: "555555" }),

  h1("2. Build Settings - Adding the Scene"),
  numbered("Open File > Build Settings (or File > Build Profiles in newer Unity versions - either one gets you to the same scene list and Build button)."),
  numbered("Look at the \"Scenes In Build\" list. If it's empty, the build will produce a window that opens to a black screen and nothing else - this is the single most common reason a first build \"doesn't work.\""),
  numbered("With your game's scene open in the Editor, click \"Add Open Scenes.\" It should appear in the list, checked, at index 0 (the top one is what loads first - there's only one scene in this project, so that's automatic)."),
  numbered("Confirm Platform is set to \"Windows, Mac, Linux\" with Target Platform \"Windows\" (or your own OS, if you're not on Windows) and Architecture \"x86_64.\" If a different platform is selected, click it in the list on the left and press \"Switch Platform\" - this can take a minute the first time."),

  h1("3. Building the Executable"),
  numbered("Click \"Build\" (not \"Build And Run\" the first time - it's fine either way, but doing a plain Build first means you can look at the output folder before anything launches)."),
  numbered("Unity asks where to save it. Create a new folder for this - something like Builds\\KestrelWatch_Win64 inside (or next to) the project, NOT inside the Assets folder. Give the build itself a file name when prompted, e.g. KestrelWatch.exe."),
  numbered("Unity compiles and packages the build - this takes anywhere from under a minute to several minutes depending on your machine. A progress bar shows in the bottom-right of the Editor."),
  numbered("When it finishes, Unity opens the output folder automatically (or you can browse to the folder you chose). You should see the .exe plus a same-named _Data folder next to it, and a couple of supporting files (UnityPlayer.dll, UnityCrashHandler64.exe) - all of this together IS the build. None of it is optional; the .exe will not run without its _Data folder sitting right next to it."),

  h1("4. Running and Testing the Build"),
  bullet("Double-click the .exe. A small Unity resolution/graphics dialog may appear first (depends on the Resolution and Presentation settings above) - Play through it, or it opens straight into the game if that dialog was disabled."),
  bullet("Run through the same Manual Play Test Plan again here, in the standalone build this time - the full thing, Sections 0-11. Most of Section 0 (and a few individual tests elsewhere, marked ▶ IDE ONLY) can't be performed outside the Editor at all - there's no Inspector or Project window in a standalone build - so mark those N/A instead of Pass/Fail rather than skipping them outright. Everything else should behave identically to the Editor pass, since this is the same compiled game, just packaged on its own."),
  bullet("There is no Stop button outside the Editor. To close the game, use the window's own close button (X) or Alt+F4. Nothing in this project currently binds a quit key or calls Application.Quit() - that's expected, not a bug, since the Editor's Stop button made one unnecessary during development. Worth knowing before you're in the Test Plan looking for a way out of a fullscreen window."),
  bullet("Standalone builds write their own log file instead of printing to a visible Console window. If something misbehaves only outside the Editor, the log is at %USERPROFILE%\\AppData\\LocalLow\\Doers of Stuff\\Kestrel Watch\\Player.log on Windows (path uses the Company Name / Product Name from Section 1) - open it in any text editor."),

  h1("5. Known Gotchas"),
  bullet("Black screen on launch: almost always an empty \"Scenes In Build\" list (Section 2) - the Editor still works fine in this case because Play mode doesn't need the build list, only an actual build does."),
  bullet("Windows SmartScreen warning (\"Windows protected your PC\"): expected for any unsigned .exe from an indie/student project - click \"More info\" then \"Run anyway.\" This is not a sign of a broken or unsafe build, just that it isn't digitally signed (code-signing certificates cost money and aren't part of this course)."),
  bullet("Antivirus false positives: occasionally flags newly-built, unsigned .exe files. Same cause as SmartScreen above - safe to allow for a build you just made yourself."),
  bullet("Sharing the build with someone else: zip the WHOLE output folder (the .exe and its _Data folder together) before sending it anywhere - sending just the .exe on its own will not run."),
  bullet("Re-building after a code change: no extra steps beyond repeating Section 3 - Unity recompiles automatically. You don't need to redo Player Settings or Build Settings unless you're changing one of those specific settings."),

  h1("6. Declaring Done"),
  p("Once the Manual Play Test Plan passes cleanly both in the Editor (Play mode) and in this standalone build, Unity is fully Code Complete and ready to serve as the master model for the next engine. Keep the build folder (or at least the .exe) around as the reference \"known-good\" build to compare future engines' output against.", { bold: true }),
];

const doc = new Document({
  numbering: numberingConfig,
  styles: brand.stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Complete Codebase - Unity Build Guide") },
    footers: { default: brand.pageFooter() },
    children,
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("Unity_Build_Guide.docx", buffer);
  console.log("done");
});
