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
const P = (t, o) => p(t, o);
const W1 = 1700, W2 = 2500, W3 = 5160;
function row(cells, head) {
  const ws = [W1, W2, W3];
  return new TableRow({ children: cells.map((c, i) => head ? headerCell(c, ws[i]) : bodyCell(c, ws[i])) });
}
const table = new Table({
  width: { size: CONTENT_WIDTH, type: WidthType.DXA }, columnWidths: [W1, W2, W3],
  rows: [
    row(["Engine", "OBS source", "Key setting"], true),
    row(["GameMaker", "Game Capture", "Window Capture will NOT capture gameplay."]),
    row(["Godot", "Window Capture", "Window Match Priority: Window Title Must Match. In the Play window's three-dot menu, uncheck Make Workspace Floating on next play."]),
    row(["Unity", "Currently full-screen capture (to change)", "Plan: separate OBS scenes for Unity and for Visual Studio."]),
  ]
});


const M1 = 1900, M2 = 2900, M3 = 4560;
function mrow(cells, head) {
  const ws = [M1, M2, M3];
  return new TableRow({ children: cells.map((c, i) => head ? headerCell(c, ws[i]) : bodyCell(c, ws[i])) });
}
const monitorTable = new Table({
  width: { size: CONTENT_WIDTH, type: WidthType.DXA }, columnWidths: [M1, M2, M3],
  rows: [
    mrow(["Monitor", "Position", "Used for (currently)"], true),
    mrow(["Large monitor", "Directly in front of Robert; to the right of the laptop monitor", "Main work: development and play testing (the engines and their play windows, Visual Studio)."]),
    mrow(["Laptop monitor", "Slightly to Robert's left, beside the large monitor", "Reference and supporting tools: Acrobat, Claude, the browser, and similar."]),
    mrow(["Small monitor", "Above the laptop monitor, also slightly to the left", "OBS itself, so it can be watched at a glance without covering any working window."]),
  ]
});

const doc = new Document({
  numbering: numberingConfig,
  styles: stylesBlock,
  sections: [{
    properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    headers: { default: brand.pageHeader("Streaming Notes") },
    footers: { default: brand.pageFooter() },
    children: [
      brand.crestParagraph(1.3, { after: 160 }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "Streaming Notes", bold: true, size: 32, color: brand.NAVY })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "OBS setup and workflow for streaming game development", size: 22, color: brand.NAVY2 })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 300 }, children: [new TextRun({ text: "VIDEO GAME CREATION", size: 16, bold: true, color: brand.GOLD_TEXT, characterSpacing: 20 })] }),
      P("A running set of notes for streaming, kept separate from the Book Notes and the class materials. Add to it as the setup changes. Entries are in Robert's own words, lightly tidied.", { italics: true, color: "555555" }),

      h2("Quick Reference"),
      table,

      h2("Note 1: Capturing Play Test Windows in OBS"),
      P("Several game engines do not embed their play-test mode in the IDE. For streaming, that leaves two choices: stream in full-screen capture, or create separate OBS scenes, each set to capture the correct window."),
      P("Current preference: avoid full-screen capture, and switch between OBS scenes as needed so that only the window you want is captured."),
      P("Process while streaming: switch to the right scene BEFORE starting a play test, so the stream captures the play window the moment it opens.", { bold: true }),
      h3("GameMaker"),
      P("The source has to be a Game Capture. A Window Capture will not capture the gameplay."),
      h3("Godot"),
      P("Use a Window Capture, with Window Match Priority set to \"Window Title Must Match\". A second setting is needed inside Godot as well, because by default Godot floats the play window. That seems to create two windows with the same title, so OBS fails to grab the right one once the game window is closed and restarted."),
      P("Fix: in the Godot Play window, select the three dots in the upper right and uncheck \"Make Workspace Floating on next play\". This puts the play window inside the IDE (sort of), which Robert prefers anyway, and makes the window consistently recognizable to OBS, which is what matters."),

      h3("Standard Window Source Settings for Game Play Screens"),
      P("Apply to the OBS window sources that capture a game's play window (not to editor or reference windows):"),
      bullet("Capture Audio: on, for game-playing screens only (the application audio route chosen in Note 4). Leave it off for reference windows such as Acrobat, Claude and the browser."),
      bullet("Capture Cursor: on."),
      bullet("Quirk: Capture Cursor only works while the captured window is selected (has focus). If you click out of the window and then move the mouse back over it, the effects of your actions still show (menus expanding, highlighting) but the pointer itself does not appear on stream until you click on the window. It makes sense once you think about it, but it is easy to miss: click the captured window once to bring the pointer back."),
      bullet("Window Match Priority: \"Match title, otherwise find window of same executable\"."),
      bullet("Transform: Fit to Screen, so the captured window always displays as large as it can on the stream canvas while keeping its proportions (right-click the source in the scene, then Transform > Fit to Screen; Ctrl+F). Do not use Stretch to Screen, which distorts the picture. Set it on every window source, not just play screens, and re-check it if a window is resized."),
      P("Possible link to the Godot problem: the Window Match Priority setting may have been part of the original Godot play-test problem, alongside the floating-window issue. Godot was previously set to \"Window Title Must Match\" (Note 1 above). Test whether the new priority setting reattaches to a restarted Godot play window on its own, with and without the floating setting changed, and record which fix is actually needed."),
      h3("Force SDR (a Window Capture option)"),
      P("What it is: an option that makes OBS ignore the monitor's color space and treat the captured window as standard dynamic range (SDR) content. It exists for computers whose display is running in Windows HDR mode: without it, SDR content captured from an HDR display can look washed out or have wrong brightness. If Windows HDR is off, it should make no difference. Users report that for real HDR games it can blow out highlights and mid-range colors. It is off by default; it is not automatic and must be set by hand."),
      P("For this setup: leave it off unless the stream looks washed out or oddly bright and Windows HDR is on. To be tested on the capture monitors (open question: is HDR enabled on any of the three monitors?)."),

      h2("Note 2: Unity Setup"),
      P("Unity is currently set up as a full-screen capture. That is suboptimal because of the constant switching between Unity and Visual Studio. Based on what has been learned about OBS, the plan is to change it to two separate scenes: one for Unity and one for Visual Studio."),

      h2("Streaming Process and Workflow"),
      P("Goal: exploit OBS much better so that moving between kinds of work is smooth and nearly automatic, for the viewer and for Robert. This matters most for class-creation streaming (the work on this course), where the stream has to jump constantly between many game engines, Claude, the browser, Acrobat and more. Today that switching is manual and ad hoc; the aim is a deliberate scene set and a repeatable routine."),
      P("Ideas to explore (not decisions yet):", { bold: true }),
      bullet("One scene per tool: a scene for each engine (and its play window), Claude, the browser, Acrobat, and the code editor, each capturing only that window, following the Note 1 rule of avoiding full-screen capture."),
      bullet("Scene-switch hotkeys: one key per scene, so the switch before a play test (Note 1) costs no mouse travel."),
      bullet("Combined scenes for common pairings: for example Claude beside an engine, or the browser beside Acrobat, so frequent back-and-forth does not need a switch at all."),
      bullet("Transitions: a quick, consistent transition so scene changes look intentional rather than jarring."),
      bullet("Starting and ending scenes: a short intro and a break/be-right-back scene, so pauses (and long Claude runs) look planned."),
      bullet("Scene naming and ordering: name scenes by tool and keep the same order every session, so hotkeys and muscle memory stay stable."),
      bullet("A written pre-stream checklist: open the tools, confirm each scene shows the right window, and check audio levels."),
      bullet("Saved scene collections: one for class creation, one for general game development, so each setup can be recalled intact."),

      h2("Workspace Layout: Three Monitors"),
      P("Current setup, to design the OBS layout around:"),
      monitorTable,
      P("Goal: an OBS window layout optimized for this arrangement, so that Robert can run the stream, watch it, and switch scenes without ever moving a working window or dragging OBS over the work. Ideas to explore (not decisions yet):", { bold: true }),
      bullet("OBS lives full-screen on the small monitor, never on the large one: the large monitor stays 100% work and is where most scenes point."),
      bullet("Use Studio Mode: the preview shows the scene about to go live and the program shows what viewers see. Switching becomes pick the scene, then transition, which suits the rule of switching BEFORE a play test."),
      bullet("Dock only what is needed on the small screen: scene list, sources, audio mixer, and a stats panel (dropped frames and bitrate). Hide or float the rest so the scene list stays large and readable."),
      bullet("Keep the chat dock on the small monitor too, if chat is being watched, so it does not take space on either working monitor."),
      bullet("Scenes that capture the large monitor (engines, play windows) use window or game capture per Note 1. Scenes for the laptop monitor tools (Acrobat, Claude, browser) can use window capture of each tool, or a display capture of the laptop monitor if one scene covering all of it is simpler. Decide by testing which is less fragile."),
      bullet("Consider a combined scene that shows an engine window from the large monitor beside a reference window from the laptop monitor, since class creation constantly pairs the two."),
      bullet("Global hotkeys: OBS hotkeys can work while another window has focus, so scene switching does not require touching the OBS monitor at all; confirm this on the real setup."),
      bullet("Mouse travel: the cursor crosses monitors to reach OBS. A hotkey set for the most common scenes avoids most of that travel."),
      bullet("Watch which monitor shows what: take care that a display capture of the wrong monitor does not leak private windows onto the stream."),

      h2("Go-Live Pre-Check Process"),
      P("A short checklist to run before going live, and a lighter version before each scene transition. The aim is to catch failures such as the microphone dropout (see Note 3) before viewers do. Draft; adjust after trying it.", { italics: true, color: "555555" }),
      h3("Before going live"),
      checkbox("Open every tool the session needs (engines, Visual Studio, Claude, browser, Acrobat) and place each on its intended monitor."),
      checkbox("Click through each scene and confirm it shows the right window and nothing private (no wrong-monitor display capture)."),
      checkbox("Confirm Windows Settings > System > Sound > Output is the HEADPHONES (not the laptop speakers) and that headphones are on, so the external microphone cannot pick up speaker sound."),
      checkbox("Speak and watch the microphone meter move; play a sound and watch the desktop audio meter move."),
      checkbox("Play something in each scene's engine or app and confirm that scene's application audio meter moves (Desktop Audio is not used; see Note 4)."),
      checkbox("Confirm the microphone is not muted and is assigned to the track that is actually streamed (Advanced Audio Properties)."),
      checkbox("Optional: turn on headphone monitoring for the microphone (headset icon beside its mute icon in the Audio Mixer) and listen briefly to confirm it is live; turn it off again if hearing your own voice is distracting (see Audio Monitoring below)."),
      checkbox("Check the OBS stats panel: dropped frames, bitrate, CPU. Fix problems before starting."),
      checkbox("Confirm the chat dock, hotkeys and, if used, the recording are set up."),
      checkbox("Start with the intro scene so any settling or last-minute fixes happen off the main content."),
      h3("Before each scene transition (especially before a play test)"),
      checkbox("Switch to the scene for the window you are about to open, BEFORE launching the play test (Note 1)."),
      checkbox("If using Studio Mode: look at the Preview, play a sound or speak, and confirm the preview scene's audio meters move (see Studio Mode and the Audio Mixer in Note 3), then transition."),
      checkbox("If not using Studio Mode: after switching, glance at the mic meter before talking."),
      h3("During the stream"),
      checkbox("Glance at the mic meter and the stats panel now and then; a flat mic meter while talking means act immediately."),
      checkbox("If audio drops: switch to the break scene, fix it, then return."),

      h2("Note 3: Microphone Dropout Incident"),
      P("On a recent stream the microphone cut out. Cause not yet identified. It was noticed too late because there was no way to see the microphone working before transitioning to a new scene. Wish: see that all audio is tracking in the Preview before transitioning."),
      P("Candidate causes to check, roughly from most to least likely:", { bold: true }),
      bullet("The microphone is a per-scene source rather than a global device. Robert uses the same microphone definition in all scenes (by accident, not design), so this cause is less likely. If it is a shared source, mute state and device carry across scenes. Optional hardening: assign the microphone under Settings > Audio > Mic/Auxiliary Audio so it is a global device."),
      bullet("The microphone is on a different audio track than the one being streamed (Advanced Audio Properties)."),
      bullet("The source was muted in that scene."),
      bullet("A device or driver hiccup in Windows, unrelated to scene changes. The OBS log (Help > Log Files > View Current Log) may show an error at the time."),
      h3("Audio Monitoring (hearing a source in your headphones)"),
      P("Robert's OBS shows two ways to control it:"),
      bullet("Each device in the Audio Mixer has a headset icon next to its mute icon, which enables or disables headphone monitoring for that device."),
      bullet("Clicking the gear icon in the lower right of the Audio Mixer opens the advanced properties for that device. Its Audio Monitoring column has two choices, Monitoring Off or On."),
      bullet("The headphones must be set as the monitoring device in Settings > Audio > Advanced > Monitoring Device. Use headphones, not speakers, or the microphone will pick up its own sound."),
      P("Effect: with monitoring on for the microphone, you hear your own voice in your headset, slightly delayed by OBS processing. Many people find that distracting, so monitoring is best used as a short check (is the mic live?) and then turned off, unless the delay does not bother you. Not yet confirmed: whether On here also keeps sending the source to the stream (it should, since the older Monitor and Output setting does). Check that the stream still carries the mic with monitoring on."),
      h3("Studio Mode and the Audio Mixer (figured out)"),
      bullet("The Preview label appears only when the preview scene includes an audio source that is NOT in the active scene. A source that is in both scenes is marked Active."),
      bullet("A preview-only source registers sound in the mixer while it is in Preview, so you can confirm it is working BEFORE transitioning. This is the ideal pre-transition check."),
      bullet("FYI, possible exception: the first time a source is loaded into the preview during a stream, it may not register sound. To be tested (see Open Items)."),

      h2("Note 4: Audio Routing"),
      P("Found while setting up: the laptop's internal speakers were the Windows output device, so the external microphone was picking up the speakers, and nothing played in the headphones. Desktop Audio in OBS only copies whatever Windows plays into the stream; it does not play anything to the headphones itself, because Windows does that."),
      P("Decisions (Robert):", { bold: true }),
      bullet("Stream with headphones on and set as the Windows output device, so the microphone never hears the speakers."),
      bullet("Do not add Desktop Audio to the stream. Capture only the microphone and the audio of the window or application being shown (application audio capture, which is a beta feature in OBS and was tested and works)."),
      bullet("Do not turn on monitoring for any source that Windows already plays to the headphones (it would be heard twice)."),
      P("Things to watch:", { bold: true }),
      bullet("Every sound source needs its own capture; an app with no capture is silent on the stream (a browser video, an app notification, each engine's play window)."),
      bullet("Application audio capture may lose its window when a play test is closed and restarted, the same weakness the Godot video capture had. Test per engine."),
      bullet("If Desktop Audio is left in a scene or in the global list, mute it as a safety net so it can never double another source."),

      h3("Capture Level vs Speaker Volume (believed, to be tested)"),
      P("Observation (Robert): the game window's audio registered at about the same level in OBS regardless of the speaker volume. This matches how Windows audio capture generally works: OBS taps the sound before the Windows master volume is applied at the output, so the master volume slider should not change the level the stream receives. What does change it: the game's own volume setting, and possibly the per-app volume in the Windows Volume Mixer (not confirmed)."),
      P("If true, the laptop speaker volume can be turned well down to reduce how much game sound the external microphone picks up, without changing the stream's game audio level. Test: play a sound, note the meter, lower the master volume, and see whether the meter holds steady."),
      h3("Options: Headphones or No Headphones"),
      P("Robert is still deciding whether to stream with or without headphones. Option summary (ideas, not decisions):", { italics: true, color: "555555" }),
      bullet("A. Headphones on, set as the Windows output device. Removes speaker bleed completely. Costs: wearing them for long streams, and a little isolation from the room."),
      bullet("B. Speakers, volume turned well down. Relies on the capture level not depending on speaker volume (test above). Some bleed may remain, depending on the microphone and where it sits."),
      bullet("C. Speakers plus reducing what the microphone picks up: a directional (cardioid) microphone close to the mouth, positioned away from the speakers, and OBS microphone filters (Noise Gate, Noise Suppression) to cut quiet background sound between words. Worth testing as a complement to B."),
      bullet("D. Headphones only during play tests. Take them off for talking-only segments if preferred; confirm the Windows output device switches back and forth cleanly (a pre-check item each time)."),
      P("Why bleed matters even when the level seems low: the game audio is captured directly AND again, slightly later, through the microphone. Viewers can hear that as an echo or doubled sound, and it can muddy the speech. Headphones or low speaker volume avoid it."),

      h2("Open Items"),
      bullet("Record the actual resolution and size of each monitor, and the OBS canvas and output resolution, so the layout can be tuned to real numbers."),
      bullet("Sketch the OBS docks layout for the small monitor and save it as a named layout."),
      bullet("Test whether a device that appears for the first time during a stream (first load into the Preview) registers sound in the mixer meter right away, or only after it has been loaded once. Note the OBS version (Help > About)."),
      bullet("Go through and validate sound levels: set and check the microphone level against the application audio in each scene (so neither drowns the other), confirm meters peak in a healthy range without clipping, and listen to a short test recording or stream before relying on the levels. Repeat for every scene that has a different application audio source."),
      bullet("Check whether Windows HDR is on for any monitor; if so, test Force SDR on window sources and note the result."),
      bullet("Test whether the Windows master volume affects the OBS application audio level (play a sound, change the volume, watch the meter). Then decide among the headphone options in Note 4."),
      bullet("Test microphone filters (Noise Gate, Noise Suppression) for reducing speaker bleed if streaming without headphones."),
      bullet("Test that application audio capture re-attaches after closing and restarting a play test, for each engine (Godot, GameMaker, Unity)."),
      bullet("Make the microphone a global audio device and delete per-scene copies; then retest scene switches for dropouts."),
      bullet("Check the OBS log from the dropout stream for audio errors."),
      bullet("Unity: build the two scenes and record the exact source types and settings that work."),
      bullet("Other engines (Scratch, and any later additions): record the source type and settings once tested."),
      bullet("Work through the workflow ideas above and record what is adopted; hotkeys look worth setting up, since the scene must change before every play test."),
    ]
  }]
});
Packer.toBuffer(doc).then(b => { fs.writeFileSync("Streaming_Notes.docx", b); console.log("wrote"); });
