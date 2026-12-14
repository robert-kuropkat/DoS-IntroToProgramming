const pptxgen = require("pptxgenjs");

const NAVY = "16305C";
const NAVY2 = "1C4A86";
const GOLD = "C99A2E";
const GOLD_L = "E8C25A";
const BG_LIGHT = "F7F9FC";
const CREAM = "F4F0E6";
const TEXT_DARK = "222222";
const TEXT_MUTE = "5A6472";

const HEAD_FONT = "Cambria";
const BODY_FONT = "Calibri";

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5

const SW = 13.333, SH = 7.5;
const LESSON_LABEL = "Lesson 12";

function bgSlide(dark, darkImg) {
  const slide = pres.addSlide();
  slide.addImage({ path: dark ? (darkImg || "bg_title.png") : "bg_content.png", x: 0, y: 0, w: SW, h: SH });
  return slide;
}

function footer(slide, dark, pageNum) {
  slide.addText("VIDEO GAME CREATION", {
    x: 0.5, y: 7.14, w: 5, h: 0.3, fontFace: BODY_FONT, fontSize: 10,
    color: dark ? GOLD_L : TEXT_MUTE, charSpacing: 2, bold: true, margin: 0,
  });
  slide.addText(LESSON_LABEL, {
    x: SW - 2.3, y: 7.14, w: 1.5, h: 0.3, fontFace: BODY_FONT, fontSize: 10,
    color: dark ? GOLD_L : TEXT_MUTE, align: "right", margin: 0,
  });
  slide.addText(String(pageNum), {
    x: SW - 0.75, y: 7.14, w: 0.45, h: 0.3, fontFace: BODY_FONT, fontSize: 10,
    color: dark ? GOLD_L : TEXT_MUTE, align: "right", margin: 0,
  });
}

function pill(slide, text, x, y, w = 1.3, dark = true) {
  slide.addShape("roundRect", {
    x, y, w, h: 0.38, rectRadius: 0.19,
    fill: { color: dark ? "0F2C52" : CREAM }, line: { color: GOLD, width: 1 },
  });
  slide.addText(text, {
    x, y, w, h: 0.38, align: "center", valign: "middle",
    fontFace: BODY_FONT, fontSize: 12, bold: true, color: dark ? GOLD_L : NAVY2, margin: 0,
  });
}

function sectionDivider(icon, title, timeTag, teaser) {
  const s = bgSlide(true, `bg_title_${icon}.png`);
  s.addText(title, { x: 3.1, y: 2.6, w: 9.2, h: 1.0, fontFace: HEAD_FONT, fontSize: 40, bold: true, color: GOLD_L, valign: "middle", margin: 0 });
  s.addText(teaser, { x: 3.15, y: 3.65, w: 9.0, h: 0.7, fontFace: BODY_FONT, fontSize: 16, color: CREAM, margin: 0 });
  pill(s, timeTag, 3.15, 4.35, 1.5, true);
  footer(s, true, page++);
  return s;
}

let page = 1;

// ---------- SLIDE 1: TITLE ----------
{
  const s = bgSlide(true, "bg_title_with_vgc.png");
  s.addText("S O U T H   L A K E   H O M E   E D U C A T O R S", {
    x: 0, y: 0.55, w: SW, h: 0.35, align: "center", fontFace: BODY_FONT,
    fontSize: 13, color: GOLD_L, charSpacing: 1, margin: 0,
  });
  s.addText("Lesson 12", {
    x: 0, y: 3.7, w: SW, h: 0.75, align: "center", fontFace: HEAD_FONT,
    fontSize: 44, bold: true, color: GOLD_L, margin: 0,
  });
  s.addText("Hearing It Happen", {
    x: 1.0, y: 4.5, w: SW - 2, h: 0.7, align: "center", fontFace: BODY_FONT,
    fontSize: 22, color: CREAM, margin: 0,
  });
  s.addText("Semester 1, Week 12  -  Sound Effects", {
    x: 0, y: 5.35, w: SW, h: 0.4, align: "center", fontFace: BODY_FONT,
    fontSize: 14, italic: true, bold: true, color: GOLD_L, margin: 0,
  });
  page++;
}

// ---------- SLIDE 2: AT A GLANCE ----------
{
  const s = bgSlide(false);
  s.addText("At a Glance", { x: 0.6, y: 0.45, w: 8, h: 0.7, fontFace: HEAD_FONT, fontSize: 38, bold: true, color: NAVY2, margin: 0 });
  s.addText("Lesson 12 objectives & materials", { x: 0.6, y: 1.05, w: 8, h: 0.4, fontFace: BODY_FONT, fontSize: 15, italic: true, color: TEXT_MUTE, margin: 0 });

  s.addText("By the end of today, students will:", { x: 0.6, y: 1.65, w: 6.6, h: 0.4, fontFace: BODY_FONT, fontSize: 16, bold: true, color: NAVY2, margin: 0 });
  const objectives = [
    "Wire sound cues into their exact matching code paths",
    "Recognize why event-driven triggers need no replay guard",
    "Formalize six lessons' worth of optional sound ideas",
    "Play a full round and hear every outcome distinctly",
  ];
  objectives.forEach((t, i) => {
    const y = 2.15 + i * 0.62;
    s.addImage({ path: "icons/check.png", x: 0.6, y, w: 0.42, h: 0.42 });
    s.addText(t, { x: 1.15, y: y - 0.03, w: 6.1, h: 0.55, fontFace: BODY_FONT, fontSize: 14.5, color: TEXT_DARK, valign: "middle", margin: 0 });
  });

  s.addShape("roundRect", { x: 7.6, y: 1.65, w: 5.15, h: 4.6, rectRadius: 0.12, fill: { color: "EDF2F8" }, line: { type: "none" } });
  s.addText("What We're Using Today", { x: 7.9, y: 1.85, w: 4.6, h: 0.4, fontFace: BODY_FONT, fontSize: 15, bold: true, color: NAVY2, margin: 0 });
  const materials = [
    "Demo laptop with all 8 engines, audio output working",
    "GameMaker (GML Visual), for the live lecture demo",
    "One new sound asset: sfx_wave.wav",
    "Everything else reuses Lessons 2-8's optional sound ideas",
    "Your own [YourName]Game project from Lesson 11 - not a new one",
  ];
  materials.forEach((t, i) => {
    const y = 2.35 + i * 0.72;
    s.addText("•", { x: 7.9, y, w: 0.25, h: 0.6, fontFace: BODY_FONT, fontSize: 15, color: GOLD, margin: 0 });
    s.addText(t, { x: 8.2, y, w: 4.4, h: 0.68, fontFace: BODY_FONT, fontSize: 12.5, color: TEXT_DARK, margin: 0 });
  });

  s.addText("IGDA framework tie-in:  Audio - sound design fundamentals (introductory); Programming - event-driven triggers, code reuse (intermediate).", {
    x: 0.6, y: 6.55, w: 12.1, h: 0.5, fontFace: BODY_FONT, fontSize: 11.5, italic: true, color: TEXT_MUTE, margin: 0,
  });

  s.addNotes("Welcome back! Last week you hit Level 2 Complete - a real, replayable game with multiple waves. Today's a lighter lesson, and honestly, one of the most fun ones all semester: your game is about to start sounding like a game. From here through Lesson 15, we're not adding new mechanics anymore. We're making the mechanics you already have feel good - sound this week, animation next week, difficulty scaling after that, and a final polish pass before the capstone.");

  footer(s, false, page++);
}

// ---------- SLIDE 3: TODAY'S AGENDA ----------
{
  const s = bgSlide(false);
  s.addText("Today's Agenda", { x: 0.6, y: 0.45, w: 8, h: 0.7, fontFace: HEAD_FONT, fontSize: 38, bold: true, color: NAVY2, margin: 0 });
  s.addImage({ path: "icons/audio.png", x: 11.6, y: 0.4, w: 0.9, h: 0.9 });

  const rows = [
    ["0:00 - 0:05", "Welcome back, Lesson 11 recap, the polish phase begins"],
    ["0:05 - 0:15", "The Sound Payoff: One New Sound, Several Existing Moments"],
    ["0:15 - 0:35", "A Dedicated Sound for Every Outcome"],
    ["0:35 - 0:45", "Why None of Today's Sounds Need a Retrigger Guard"],
    ["0:45 - 0:55", "Introduce lab exercise, hand out engine-specific handouts"],
    ["LAB TIME", "— Hearing It Happen —"],
    ["0:55 - 1:50", "Wire up every sound, test a full round by ear"],
    ["1:50 - 2:00", "Exit check: play a round for the class"],
  ];

  let y = 1.4;
  rows.forEach(([time, seg]) => {
    const isDivider = time === "LAB TIME";
    const rowH = isDivider ? 0.46 : 0.56;
    s.addShape("roundRect", {
      x: 0.6, y, w: 12.1, h: rowH, rectRadius: 0.08,
      fill: { color: isDivider ? GOLD : "FFFFFF" },
      line: { color: "DCE3EC", width: isDivider ? 0 : 1 },
    });
    s.addText(time, {
      x: 0.9, y, w: 2.3, h: rowH, valign: "middle", fontFace: BODY_FONT,
      fontSize: isDivider ? 12.5 : 13, bold: true, color: isDivider ? NAVY : NAVY2, margin: 0,
    });
    s.addText(seg, {
      x: 3.3, y, w: 9.2, h: rowH, valign: "middle", fontFace: BODY_FONT,
      fontSize: isDivider ? 12.5 : 12.3, bold: isDivider, italic: isDivider,
      color: isDivider ? NAVY : TEXT_DARK, margin: 0,
    });
    y += rowH + 0.1;
  });

  s.addNotes("Today's plan at a glance: a short recap, the sound payoff concept, a live demo of wiring every sound into existing branches, a quick note on why none of today's sounds need a replay guard, then into lab time to build it out on each student's own engine.");

  footer(s, false, page++);
}

// ---------- SLIDE 4: SECTION - Welcome Back ----------
sectionDivider("book", "Welcome Back", "5 min", "Level 2 Complete is done. The polish phase begins.");

// ---------- SLIDE 5: Welcome Back content ----------
{
  const s = bgSlide(false);
  s.addText("Welcome Back", { x: 0.6, y: 0.45, w: 9.5, h: 0.7, fontFace: HEAD_FONT, fontSize: 34, bold: true, color: NAVY2, margin: 0 });
  pill(s, "5 min", 11.4, 0.5, 1.3, false);

  s.addText("Quick recap of Lesson 11:", { x: 0.6, y: 1.5, w: 11.5, h: 0.4, fontFace: BODY_FONT, fontSize: 16, bold: true, color: NAVY2, margin: 0 });
  const points = [
    "Level 2 Complete reached - a real, replayable game with multiple waves",
    "No new mechanics from here through Lesson 15 - just making the loop feel good",
    "Today: sound. Next: animation, difficulty scaling, and a final polish pass",
  ];
  points.forEach((t, i) => {
    const y = 2.0 + i * 0.85;
    s.addImage({ path: "icons/check.png", x: 0.6, y, w: 0.4, h: 0.4 });
    s.addText(t, { x: 1.15, y: y - 0.08, w: 11.3, h: 0.75, fontFace: BODY_FONT, fontSize: 15, color: TEXT_DARK, valign: "middle", margin: 0 });
  });

  s.addShape("roundRect", { x: 0.6, y: 4.75, w: 12.1, h: 1.5, rectRadius: 0.12, fill: { color: "EDF2F8" }, line: { type: "none" } });
  s.addImage({ path: "icons/audio.png", x: 0.85, y: 5.0, w: 0.6, h: 0.6 });
  s.addText("Open your own project from last week today, not a new one. One new sound file is provided - sfx_wave.wav - everything else may already be in your project from earlier optional ideas.", {
    x: 1.65, y: 4.95, w: 10.8, h: 1.05, valign: "middle", fontFace: BODY_FONT, fontSize: 14, color: TEXT_DARK, margin: 0,
  });

  s.addNotes("Quick question - by a show of hands, who's built one of the optional 'add a sound' ideas along the way? Lesson 2's movement beep, Lesson 3's shoot sound, Lesson 4's hit sound, Lesson 6's victory sound, Lesson 8's life-lost and game-over sounds? However many hands went up, here's the deal: today, every one of those sounds becomes required for everyone, plus one brand-new sound - a wave-clear cue.");

  footer(s, false, page++);
}

// ---------- SLIDE 6: SECTION - The Sound Payoff ----------
sectionDivider("design", "The Sound Payoff", "10 min", "One new sound, several moments you already built.");

// ---------- SLIDE 7: Sound Payoff content ----------
{
  const s = bgSlide(false);
  s.addText("One New Sound, Several Existing Moments", { x: 0.6, y: 0.45, w: 10.8, h: 0.7, fontFace: HEAD_FONT, fontSize: 30, bold: true, color: NAVY2, margin: 0 });
  pill(s, "10 min", 11.4, 0.5, 1.3, false);

  s.addShape("roundRect", { x: 0.6, y: 1.5, w: 12.1, h: 1.6, rectRadius: 0.12, fill: { color: "EDF2F8" }, line: { type: "none" } });
  s.addImage({ path: "icons/design.png", x: 0.85, y: 1.75, w: 0.55, h: 0.55 });
  s.addText("Since Lesson 2, six lessons quietly offered an optional 'add a sound' idea. Today, every one of those sounds becomes required for everyone - shoot, explosion, life lost, and game over - plus one brand-new sound, matching the capstone's Level 3 feature list exactly.", {
    x: 1.6, y: 1.65, w: 10.9, h: 1.3, valign: "middle", fontFace: BODY_FONT, fontSize: 14.5, color: TEXT_DARK, margin: 0,
  });

  s.addText("No new logic today - just one more line at each place you already built.", {
    x: 0.6, y: 3.35, w: 11.9, h: 0.6, fontFace: BODY_FONT, fontSize: 15, bold: true, color: NAVY2, margin: 0,
  });

  s.addShape("roundRect", { x: 0.6, y: 4.15, w: 12.1, h: 1.85, rectRadius: 0.12, fill: { color: "0F2C52" }, line: { color: GOLD, width: 1 } });
  const sounds = ["Shoot - when you fire", "Explosion - when a hit lands", "Wave Clear - a non-final wave ends (NEW)", "Life Lost / Game Over - a life or the round ends"];
  sounds.forEach((t, i) => {
    s.addImage({ path: "icons/check.png", x: 0.9 + (i % 2) * 5.9, y: 4.4 + Math.floor(i / 2) * 0.7, w: 0.36, h: 0.36 });
    s.addText(t, { x: 1.32 + (i % 2) * 5.9, y: 4.38 + Math.floor(i / 2) * 0.7, w: 5.4, h: 0.4, valign: "middle", fontFace: BODY_FONT, fontSize: 14, color: CREAM, margin: 0 });
  });

  s.addNotes("Here's the key idea: every one of these sounds gets added to a spot in your code that ALREADY exists - the exact moment you fire a shot, the exact moment a bullet hits an enemy, the exact branch where a wave advances, the exact branch where you lose a life or the game ends. No new logic. Just one more line at each place you already built, or are building for the first time if you skipped the optional version.");

  footer(s, false, page++);
}

// ---------- SLIDE 8: SECTION - A Dedicated Sound for Every Outcome ----------
sectionDivider("programming", "A Dedicated Sound for Every Outcome", "20 min", "One outcome, one sound, wired directly into its branch.");

// ---------- SLIDE 9: A Dedicated Sound for Every Outcome content ----------
{
  const s = bgSlide(false);
  s.addText("One Outcome, One Dedicated Sound", { x: 0.6, y: 0.45, w: 10.5, h: 0.7, fontFace: HEAD_FONT, fontSize: 32, bold: true, color: NAVY2, margin: 0 });
  pill(s, "20 min", 11.4, 0.5, 1.3, false);

  s.addText("Shoot and hit sounds are easy - one sound each, already wired since Lessons 3-4. For win, wave-clear, life-lost, and game-over: each gets its own dedicated sound, wired directly into the branch that already decides it.", {
    x: 0.6, y: 1.45, w: 11.9, h: 0.9, fontFace: BODY_FONT, fontSize: 14.5, bold: true, color: NAVY2, margin: 0,
  });

  s.addShape("roundRect", { x: 0.6, y: 2.55, w: 12.1, h: 1.7, rectRadius: 0.12, fill: { color: "EDF2F8" }, line: { type: "none" } });
  s.addImage({ path: "icons/programming.png", x: 0.85, y: 2.8, w: 0.55, h: 0.55 });
  s.addText("GameMaker demo: on obj_bullet's win-check (from Lesson 11), add a Play Audio block for sfx_win on the True output and sfx_wave on the False output. On obj_enemy's escape branch, confirm sfx_gameover/sfx_lifelost (from Lesson 8) are already wired in.", {
    x: 1.6, y: 2.7, w: 10.9, h: 1.4, valign: "middle", fontFace: BODY_FONT, fontSize: 13.5, color: TEXT_DARK, margin: 0,
  });

  s.addShape("roundRect", { x: 0.6, y: 4.45, w: 12.1, h: 1.4, rectRadius: 0.12, fill: { color: "0F2C52" }, line: { color: GOLD, width: 1 } });
  s.addText("Every engine in this course uses the same dedicated-per-event pattern - no shared sound player swapping between clips anywhere. Simple, consistent, easy to audit later.", {
    x: 0.9, y: 4.65, w: 11.5, h: 1.0, valign: "middle", fontFace: BODY_FONT, fontSize: 13.5, italic: true, color: CREAM, margin: 0,
  });

  s.addNotes("Shoot and hit sounds are easy - they already live on obj_player and obj_bullet, one sound each, and if you built them back in Lessons 3 and 4, they need zero changes today. The more interesting part: win, wave-clear, and lose can never all happen at the same time, but notice we're not building one shared sound that swaps between clips - we're keeping the same pattern Lesson 8 already established: one dedicated Play Audio block per outcome, living directly in the branch that decides it. This is the same reuse idea you've seen all semester, just applied to a sound block instead of a function - and every engine in this course uses the exact same approach.");

  footer(s, false, page++);
}

// ---------- SLIDE 10: SECTION - Why No Retrigger Guard ----------
sectionDivider("wrench", "No Retrigger Guard Needed", "10 min", "Why today's sounds are safe by construction.");

// ---------- SLIDE 11: Retrigger Guard content ----------
{
  const s = bgSlide(false);
  s.addText("Why No Retrigger Guard?", { x: 0.6, y: 0.45, w: 9.5, h: 0.7, fontFace: HEAD_FONT, fontSize: 34, bold: true, color: NAVY2, margin: 0 });
  pill(s, "10 min", 11.4, 0.5, 1.3, false);

  s.addShape("roundRect", { x: 0.6, y: 1.5, w: 12.1, h: 1.7, rectRadius: 0.12, fill: { color: "EDF2F8" }, line: { type: "none" } });
  s.addImage({ path: "icons/wrench.png", x: 0.85, y: 1.75, w: 0.55, h: 0.55 });
  s.addText("Lesson 2's beep-beep needed an explicit stop call because it was continuous. Today's sounds are one-shot - they finish on their own. But there's a second reason they're safe: every one lives inside a branch that only runs once per actual event.", {
    x: 1.6, y: 1.65, w: 10.9, h: 1.4, valign: "middle", fontFace: BODY_FONT, fontSize: 13.5, color: TEXT_DARK, margin: 0,
  });

  s.addShape("roundRect", { x: 0.6, y: 3.4, w: 12.1, h: 1.7, rectRadius: 0.12, fill: { color: "0F2C52" }, line: { color: GOLD, width: 1 } });
  s.addImage({ path: "icons/chat.png", x: 0.85, y: 3.63, w: 0.55, h: 0.55 });
  s.addText("TIC-80 note: Lesson 6's optional win sound may have needed a hasWon guard flag back then, since the check ran every frame. Lesson 10/11's restructuring moved it into a one-time hit branch - that old guard flag can be removed now if it's still there.", {
    x: 1.6, y: 3.55, w: 10.9, h: 1.4, valign: "middle", fontFace: BODY_FONT, fontSize: 13, italic: true, color: CREAM, margin: 0,
  });

  s.addText("Good structure, built for one reason, quietly solves a second problem later.", {
    x: 0.6, y: 5.3, w: 12.1, h: 0.5, fontFace: BODY_FONT, fontSize: 14, bold: true, color: NAVY2, margin: 0,
  });

  s.addNotes("Here's something worth noticing: none of today's sounds need any kind of 'don't replay this every frame' guard. A one-shot sound fires once and finishes on its own - it doesn't need turning off. But there's a second reason today's sounds are safe: every single one of them lives inside a branch that ONLY runs once per actual event. TIC-80 students specifically: if you built Lesson 6's optional win sound, you may have needed a guard flag back then, because the check ran every frame. As of Lesson 10 and 11's restructuring, that's no longer true - it's safe to remove that old guard flag today.");

  footer(s, false, page++);
}

// ---------- SLIDE 12: SECTION - Today's Exercise & Lab ----------
sectionDivider("production", "Today's Exercise & Lab", "10 min", "Hearing It Happen - wiring up every sound.");

// ---------- SLIDE 13: Exercise / Levels ----------
{
  const s = bgSlide(false);
  s.addText("Hearing It Happen", { x: 0.6, y: 0.45, w: 9.5, h: 0.7, fontFace: HEAD_FONT, fontSize: 34, bold: true, color: NAVY2, margin: 0 });
  pill(s, "10 min", 11.4, 0.5, 1.3, false);

  s.addText("Wire every sound into the exact branches that already represent their events - built on top of your existing project.", {
    x: 0.6, y: 1.4, w: 11.9, h: 0.65, fontFace: BODY_FONT, fontSize: 14.5, color: TEXT_DARK, margin: 0,
  });

  const levels = [
    ["Level 1 - Minimal", "Every expected sound plays at the correct moment, at least once each.", "MVP - a complete finish for today."],
    ["Level 2 - Complete", "Every sound fires reliably every time, none interfere with each other.", "Everything works end to end."],
    ["Level 3 - Refined", "Add the optional win sound, pitch/volume variety, or tidy the code.", "Ready to share."],
  ];
  let lx = 0.6;
  levels.forEach(([title, desc, tag]) => {
    s.addShape("roundRect", { x: lx, y: 2.3, w: 3.9, h: 2.1, rectRadius: 0.1, fill: { color: "EDF2F8" }, line: { color: "DCE3EC", width: 1 } });
    s.addText(title, { x: lx + 0.2, y: 2.45, w: 3.5, h: 0.4, fontFace: BODY_FONT, fontSize: 14.5, bold: true, color: NAVY2, margin: 0 });
    s.addText(desc, { x: lx + 0.2, y: 2.9, w: 3.5, h: 1.0, fontFace: BODY_FONT, fontSize: 12, color: TEXT_DARK, margin: 0 });
    s.addText(tag, { x: lx + 0.2, y: 3.9, w: 3.5, h: 0.4, fontFace: BODY_FONT, fontSize: 11.5, italic: true, color: GOLD, margin: 0 });
    lx += 4.1;
  });

  s.addShape("roundRect", { x: 0.6, y: 4.7, w: 12.1, h: 1.55, rectRadius: 0.12, fill: { color: "0F2C52" }, line: { color: GOLD, width: 1 } });
  s.addImage({ path: "icons/audio.png", x: 0.85, y: 4.92, w: 0.55, h: 0.55 });
  s.addText("Play a full round OUT LOUD today - a shot, a hit, an early wave clear, and separately a lost life and a loss - and confirm every sound genuinely different from the others.", {
    x: 1.6, y: 4.82, w: 10.9, h: 1.3, valign: "middle", fontFace: BODY_FONT, fontSize: 12.5, color: CREAM, margin: 0,
  });

  s.addNotes("For lab today, open your own project from last week - not a new one. One new sound file is provided (sfx_wave.wav); everything else you may already have from earlier optional ideas, or will be building for the first time if you skipped them. Goal for today: play a full round out loud and confirm every sound genuinely different from the others. Questions before we start lab? Let's make some noise.");

  footer(s, false, page++);
}

// ---------- SLIDE 14: Lab Time Notes ----------
{
  const s = bgSlide(false);
  s.addText("Lab Time Notes", { x: 0.6, y: 0.45, w: 9.5, h: 0.7, fontFace: HEAD_FONT, fontSize: 34, bold: true, color: NAVY2, margin: 0 });
  s.addImage({ path: "icons/wrench.png", x: 11.5, y: 0.4, w: 1.0, h: 1.0 });

  const notes = [
    "Remind students who skipped the optional Lessons 2/3/4/6/8 ideas that today's Handout gives them full instructions, not just \"add one sound.\"",
    "Watch for a sound call placed outside the correct if/else branch - causes two round-ending sounds to play together on the same frame.",
    "Listen as you circulate this week, not just watch the screen - a wrong or missing sound is often faster to catch by ear than by reading code.",
    "This is a lighter week - if a cluster finishes early, point them at Level 3 ideas rather than moving ahead to next week's material.",
  ];
  notes.forEach((t, i) => {
    const y = 1.75 + i * 1.15;
    s.addImage({ path: "icons/check.png", x: 0.6, y, w: 0.42, h: 0.42 });
    s.addText(t, { x: 1.2, y: y - 0.15, w: 11.3, h: 0.9, fontFace: BODY_FONT, fontSize: 13.5, color: TEXT_DARK, valign: "middle", margin: 0 });
  });

  s.addNotes("The most common issue this week isn't a bug so much as a missing step. Watch for a sound call placed outside the correct if/else branch, causing two round-ending sounds to play together. This is a good week to actually listen as you circulate, not just watch the screen. If a student's speakers aren't working, sound logic can still be verified visually for now - don't let a hardware issue block progress. If a cluster finishes early, point them at the Level 3 ideas rather than moving ahead to next week's material.");

  footer(s, false, page++);
}

// ---------- SLIDE 15: Protect Your Project - Why Backups Matter ----------
{
  const s = bgSlide(false);
  s.addText("Protect Your Project", { x: 0.6, y: 0.45, w: 9.5, h: 0.7, fontFace: HEAD_FONT, fontSize: 34, bold: true, color: NAVY2, margin: 0 });
  s.addImage({ path: "icons/shield.png", x: 11.5, y: 0.4, w: 1.0, h: 1.0 });

  s.addText("A few students have already lost work this way - worth two minutes before we wrap up today.", {
    x: 0.6, y: 1.3, w: 11.9, h: 0.5, fontFace: BODY_FONT, fontSize: 15, italic: true, color: TEXT_MUTE, margin: 0,
  });

  s.addShape("roundRect", { x: 0.6, y: 1.95, w: 12.1, h: 2.3, rectRadius: 0.12, fill: { color: "EDF2F8" }, line: { type: "none" } });
  s.addImage({ path: "icons/wrench.png", x: 0.85, y: 2.2, w: 0.55, h: 0.55 });
  s.addText("Game engines and IDEs are constantly writing and maintaining files behind the scenes - not just when you hit Save. If your computer sleeps, hibernates, or loses power WHILE one of those files is being written, that file can end up corrupted - and a corrupted project file often means the whole game won't load again.", {
    x: 1.6, y: 2.1, w: 10.9, h: 2.0, valign: "middle", fontFace: BODY_FONT, fontSize: 14.5, color: TEXT_DARK, margin: 0,
  });

  s.addText("This isn't rare or exotic - it's the single most common way students have lost work in this course so far.", {
    x: 0.6, y: 4.45, w: 11.9, h: 0.6, fontFace: BODY_FONT, fontSize: 15, bold: true, color: NAVY2, margin: 0,
  });

  s.addShape("roundRect", { x: 0.6, y: 5.25, w: 12.1, h: 1.45, rectRadius: 0.12, fill: { color: "0F2C52" }, line: { color: GOLD, width: 1 } });
  s.addText("The good news: the fix is a habit, not a tool. The next slide covers the four steps that prevent this entirely.", {
    x: 0.9, y: 5.45, w: 11.5, h: 1.05, valign: "middle", fontFace: BODY_FONT, fontSize: 14.5, italic: true, color: CREAM, margin: 0,
  });

  s.addNotes("A few students have already lost work to this exact problem, so it's worth two minutes before we wrap up. Game engines and IDEs are constantly writing and maintaining files behind the scenes, not just when you hit Save. If your computer sleeps, hibernates, or loses power while one of those files is being written, that file can end up corrupted - and a corrupted project file often means the whole game won't load again. This isn't rare or exotic; it's genuinely the most common way students have lost work so far. The good news: the fix is a habit, not a tool.");

  footer(s, false, page++);
}

// ---------- SLIDE 16: Your Backup Habit ----------
{
  const s = bgSlide(false);
  s.addText("Your Backup Habit", { x: 0.6, y: 0.45, w: 9.5, h: 0.7, fontFace: HEAD_FONT, fontSize: 34, bold: true, color: NAVY2, margin: 0 });
  pill(s, "4 steps", 11.4, 0.5, 1.3, false);

  const steps = [
    ["1. Battery backup", "Desktop: a UPS, even a small one, just enough to shut down cleanly. Laptop: a laptop with an actual working battery - don't run a laptop with a dead/removed battery on wall power alone."],
    ["2. Save often", "File > Save, Ctrl-S, or your engine's own save command - don't wait until you're \"done\" for the day."],
    ["3. Clean exit, every time", "Fully close the engine/IDE before powering off, sleeping, or walking away - never just close the lid or pull the plug while it's still open."],
    ["4. Back up after shutdown", "Once the application is fully closed, back up your project - every session, not just occasionally."],
  ];
  steps.forEach(([title, desc], i) => {
    const y = 1.35 + i * 1.1;
    s.addShape("roundRect", { x: 0.6, y, w: 12.1, h: 1.0, rectRadius: 0.1, fill: { color: "FFFFFF" }, line: { color: "DCE3EC", width: 1 } });
    s.addText(title, { x: 0.85, y: y + 0.08, w: 3.0, h: 0.85, valign: "middle", fontFace: BODY_FONT, fontSize: 14, bold: true, color: NAVY2, margin: 0 });
    s.addText(desc, { x: 3.95, y: y + 0.08, w: 8.6, h: 0.85, valign: "middle", fontFace: BODY_FONT, fontSize: 12, color: TEXT_DARK, margin: 0 });
  });

  s.addText("Backup methods: your engine's own export/import, a plain copy of the project folder, or a version control system like git (local and/or GitHub/GitLab). Full engine-by-engine instructions and a git mini-tutorial are in the Backups Sidebar handout.", {
    x: 0.6, y: 5.95, w: 12.1, h: 0.75, fontFace: BODY_FONT, fontSize: 12.5, italic: true, color: TEXT_MUTE, margin: 0,
  });

  s.addNotes("Four steps prevent nearly all of this: one, a battery backup - a UPS for a desktop, or just a laptop with an actual working battery instead of running on wall power alone. Two, save often - File-Save, Ctrl-S, whatever your engine's command is, don't wait until you're done for the day. Three, always cleanly exit and shut down the application before powering off or walking away - never just close the lid or pull the plug with it still open. Four, once the application is fully shut down, back up your project - every session. Backup methods include your engine's own export/import process if it has one, a plain copy/paste of the project folder, or a version control system like git, locally and/or with a free hosted service like GitHub or GitLab. Full instructions, engine by engine, plus a git mini-tutorial, are in the Backups Sidebar handout - point students to it.");

  footer(s, false, page++);
}

// ---------- SLIDE 17: Closing ----------
{
  const s = bgSlide(true, "bg_title_with_slhe.png");
  s.addText("It Sounds Like a Game!", { x: 0, y: 2.45, w: SW, h: 0.8, align: "center", fontFace: HEAD_FONT, fontSize: 40, bold: true, color: GOLD_L, margin: 0 });
  s.addText("A shot, an explosion, a wave clear, a life lost, a game over - five moments, five distinct cues.", {
    x: 1.5, y: 3.35, w: SW - 3, h: 0.6, align: "center", fontFace: BODY_FONT, fontSize: 16, color: CREAM, margin: 0,
  });
  s.addText("Next week: basic animation - an explosion effect, a hit flash/reaction.", {
    x: 1.5, y: 4.0, w: SW - 3, h: 0.6, align: "center", fontFace: BODY_FONT, fontSize: 15, color: CREAM, margin: 0,
  });
  s.addText("Keep playtesting a full round at home if you'd like - try a Level 3 sound idea if you haven't already.", {
    x: 1.5, y: 4.7, w: SW - 3, h: 0.6, align: "center", fontFace: BODY_FONT, fontSize: 13, italic: true, color: "9FB6D6", margin: 0,
  });
  footer(s, true, page++);
}

pres.writeFile({ fileName: "Lesson_12_Slides.pptx" }).then(() => console.log("done"));
