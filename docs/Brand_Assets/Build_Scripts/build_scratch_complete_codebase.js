const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, ShadingType, LevelFormat, ImageRun } = require("docx");
const brand = require("./brand.js");
const { renderBlocksToPng } = require("./scratch_block_render.js");

function h1(text) { return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] }); }
function h2(text) { return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] }); }
function h3(text) { return new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(text)] }); }
function p(text, opts = {}) { return new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text, ...opts })] }); }
function bullet(text) { return new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { after: 60 }, children: [new TextRun(text)] }); }

const numberingConfig = {
  config: [
    { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
  ]
};

// STANDARD BLOCK SIZE, fixed for the whole document: both of these are
// constants applied identically to every image, never computed per-image
// from that image's own width/height. That's deliberate - an EARLIER
// version of this document scaled each image down independently to fit a
// box, which meant a wide script's blocks ended up visibly smaller than a
// narrow script's, page to page, for no reason a reader could see - exactly
// the "unsettling" inconsistency this version avoids. SB_SCALE is
// scratchblocks' own internal layout scale (how big a block is before
// rasterizing); DISPLAY_RATIO is the one constant conversion from that raw
// PNG's pixels down to the size actually placed in the document. Change
// either and EVERY block in the document gets bigger/smaller together, in
// lockstep - never just one image.
const SB_SCALE = 1.3;
// 0.36, not 0.5: this only matters because of a few actual measurements,
// not guesswork. A handful of the game's scripts nest several levels deep
// (a forever containing an if/else containing another if/else...), and a
// single atomic block at the bottom of that chain still has to show EVERY
// enclosing opener for context when it can't be split any further on its
// own - measured at 0.5, the tallest of those unavoidable cases came out
// to 918px, taller than the page itself. Separately, this project's widest
// single conditions (e.g. the Enemy formation-edge check) rendered up to
// 928px wide at 0.5 - wider than the whole 816px page, meaning the RIGHT
// EDGE of that block would have been physically cut off by the page
// boundary, not just visually crowding the margin. 0.36 was chosen by
// taking those two actual worst-case measurements and scaling both down
// until the wider of the two comfortably clears the full page width, with
// the height case clearing by an even wider margin - see the verification
// note after MAX_CHUNK_HEIGHT_PX.
const DISPLAY_RATIO = 0.36;
// Letter-size page (12240 x 15840 twips = 8.5in x 11in - this document uses
// US Letter, not A4), 1440-twip margins on all sides: 9360 twips = 6.5in
// wide, 12960 twips = 9in tall of usable content area, which is 624px x
// 864px at 96dpi. MAX_CHUNK_HEIGHT_PX is deliberately well under that 864px
// ceiling - it has to leave room for whatever heading/note text sits above
// an image on the same page, and leave a little breathing room besides.
// This is the target for ordinary splitting; it does NOT bound the rare
// "no safe split point" fallback leaves above - those are bounded instead
// by DISPLAY_RATIO itself being chosen small enough that even the worst of
// them clears the page (verified after each build by measuring every
// image's actual height in the finished .docx, not assumed).
const MAX_CHUNK_HEIGHT_PX = 620;

async function renderOne(code) {
  const { buffer, width, height } = await renderBlocksToPng(code, { scale: SB_SCALE });
  return { buffer, dispW: Math.round(width * DISPLAY_RATIO), dispH: Math.round(height * DISPLAY_RATIO) };
}

function imageParagraph({ buffer, dispW, dispH }) {
  return new Paragraph({
    spacing: { before: 80, after: 240 },
    children: [new ImageRun({ data: buffer, transformation: { width: dispW, height: dispH }, type: "png" })],
  });
}

// Flowchart-style connector blocks, not scaling tricks, are how this
// document handles a script too long for one page. Every connector is a
// plain, short, ALL-CAPS, hyphen-joined (no spaces - see the note below)
// line of text that doesn't match any real Scratch block, which
// scratchblocks renders as its own "unrecognized block" fallback - a real
// block shape, with the matching notch/tab that plugs into its neighbors,
// restyled (see scratch_block_render.js's styleConnectorBlocks) as a plain
// white block with a light grey diagonal hatch, so it's immediately obvious
// it isn't one of the five real category colors. The SAME label closes the
// page where a script's content was cut and opens the page where it picks
// back up, exactly like a connector circle in a flowchart - a short, loop
// in place, and an if/then branch whose own body is too long to print in
// place both use this same mechanism (a "continuation" and an "insert" in
// Robert's terms), since a reader doesn't need to tell them apart - it's
// the same promise either way: "the rest of this is right here, labeled."
let connectorCounter = 0;
function nextConnectorLabel(hint) {
  const letter = String.fromCharCode(65 + (connectorCounter % 26));
  connectorCounter += 1;
  // A single hyphen-joined token, never a phrase with spaces - scratchblocks
  // lays out an unrecognized multi-word label with NO gap between words
  // (confirmed empirically: "CONTINUES AS A" renders as "CONTINUESASA",
  // unreadable), but treats one hyphenated token as plain text and prints
  // it exactly as written.
  return hint ? `${hint}-${letter}` : letter;
}

// --- Splitting core -------------------------------------------------------
//
// A script is modeled as a stack of enclosing "openers" (e.g. ["forever",
// "if <cond> then"], outermost first) plus a flat `body`: the lines
// strictly inside the innermost opener, fully depth-balanced on its own
// (every nested block it contains is already closed within it). `wrapAll`
// re-assembles real, renderable scratchblocks source from that shape by
// printing the openers in order, then the body, then one "end" per opener.
//
// Splitting `body` happens in two ways, tried in this order:
//   1. If `body` contains more than one top-level (depth-0-relative-to-body)
//      statement, cut between two of them - this is the common case (a
//      script, or a loop/if body, with several sibling statements).
//   2. If `body` is exactly ONE compound statement (its own opener plus a
//      nested body plus its own closing "end", e.g. a single if/else that's
//      by itself too tall to fit), DESCEND: push that statement's opener
//      onto the stack and recurse on ITS inner body. This is what the
//      earlier version of this code was missing - it only ever looked for
//      siblings at the outermost level of a piece, so a lone oversized
//      if/else nested inside a forever had nowhere to be cut and the
//      recursion that was supposed to shrink it kept re-wrapping the exact
//      same unchanged content in a fresh connector label, forever (this was
//      a real, reproduced infinite loop, not a hypothetical). Descending
//      strictly reduces nesting depth each time, and nesting depth is
//      finite, so this always terminates.
//
// `header` (the connector label that reopens this body, if this call is
// itself the tail-half of an earlier split) and `trailer` (the connector
// label this body must close into, if it's the head-half) are threaded
// through separately from `body` rather than spliced into it before
// searching for cuts - if either were just spliced in, the first case
// above would "discover" a totally spurious boundary right next to it and
// cut there, isolating that label alone as its own piece while leaving the
// real content completely unreduced next to a BRAND NEW label; the next
// recursion would do the same thing to that new label, forever (this is
// exactly the infinite loop this code originally shipped with - caught
// only for the trailing case at first, then reproduced again, just as
// deep, for the leading case). Keeping both out of the boundary search
// entirely closes it off for good.
function wrapAll(openers, header, body, trailer) {
  const out = [...openers, ...header, ...body, ...trailer];
  for (let i = 0; i < openers.length; i++) out.push("end");
  return out.join("\n");
}

// Depth-0-relative-to-`body` cut points: places where body returns to its
// own base level between two complete statements (never through the middle
// of an if/else or loop, never splitting a statement from a trailing
// "else"/"end" that has to stay attached to it).
function findBoundaries(body) {
  const before = [], after = [];
  let depth = 0;
  for (const raw of body) {
    const t = raw.trim();
    before.push(depth);
    if (t === "end") depth -= 1;
    else if (t === "forever" || /^repeat\s*\(/.test(t) || /\bthen$/.test(t)) depth += 1;
    after.push(depth);
  }
  const boundaries = [];
  for (let i = 0; i < body.length - 1; i++) {
    if (after[i] === 0 && before[i + 1] === 0) {
      const nextTrim = body[i + 1].trim();
      if (nextTrim !== "else" && nextTrim !== "end") boundaries.push(i);
    }
  }
  return boundaries;
}

async function splitBody(openers, header, body, trailer, hint, _depth = 0) {
  // Defense-in-depth: real scripts in this project never need more than a
  // handful of connector splits or nesting levels, so recursion this deep
  // means something isn't shrinking - safer to stop and say so than spin.
  if (_depth > 25) {
    console.warn("WARNING: splitBody recursion exceeded safety limit, left as one tall image:", (openers[0] || body[0] || "").slice(0, 60));
    return [imageParagraph(await renderOne(wrapAll(openers, header, body, trailer)))];
  }

  const full = await renderOne(wrapAll(openers, header, body, trailer));
  if (full.dispH <= MAX_CHUNK_HEIGHT_PX) return [imageParagraph(full)];

  const boundaries = findBoundaries(body);

  if (boundaries.length) {
    const label = nextConnectorLabel(hint);

    // Binary search for the largest boundary whose head piece (WITH its
    // own closing connector label already attached) still fits - height
    // only grows as the piece covers more lines, so this is a valid binary
    // search, and cuts render calls from O(n) to O(log n) per split.
    let lo = 0, hiIdx = boundaries.length - 1, cutIdx = -1;
    while (lo <= hiIdx) {
      const mid = (lo + hiIdx) >> 1;
      const candBody = body.slice(0, boundaries[mid] + 1);
      const t = await renderOne(wrapAll(openers, header, candBody, [label]));
      if (t.dispH <= MAX_CHUNK_HEIGHT_PX) { cutIdx = mid; lo = mid + 1; }
      else { hiIdx = mid - 1; }
    }
    const cut = cutIdx === -1 ? boundaries[0] : boundaries[cutIdx]; // even the smallest possible head overflows - rare; recursion below splits it further

    const headBody = body.slice(0, cut + 1);
    const headImg = await renderOne(wrapAll(openers, header, headBody, [label]));
    const imagesA = headImg.dispH <= MAX_CHUNK_HEIGHT_PX
      ? [imageParagraph(headImg)]
      : await splitBody(openers, header, headBody, [label], hint, _depth + 1);

    const tailBody = body.slice(cut + 1);
    const imagesB = await splitBody(openers, [label], tailBody, trailer, hint, _depth + 1);

    return [...imagesA, ...imagesB];
  }

  // No sibling statements in `body` - it's either one atomic line (can't
  // split further, give up) or exactly one compound statement. Descend
  // into the latter: strip its own opener/closer off and recurse on its
  // inner body, one nesting level deeper. `header` travels with the
  // openers stack (it still has to appear before whatever real content
  // comes first), `trailer` travels with the body being split.
  if (body.length <= 1) {
    console.warn("WARNING: oversized leaf has no safe split point, left as one tall image:", (body[0] || "").slice(0, 60));
    return [imageParagraph(full)];
  }
  const stmtOpener = body[0];
  const innerBody = body.slice(1, -1); // drop the statement's own opener and its matching "end"
  return await splitBody([...openers, stmtOpener], header, innerBody, trailer, hint, _depth + 1);
}

async function blockImages(code, hint) {
  return await splitBody([], [], code.split("\n"), [], hint, 0);
}

// Each entry mirrors the companion "_Script" (text/pseudocode) document's
// sprite list and section breakdown exactly, one for one - see that
// document's own notes for the full architecture reasoning (why the Enemy
// sprite's original copy acts as a formation referee, why broadcasts carry
// no parameters, and so on). This document renders the SAME scripts as
// actual Scratch block images instead of block-pseudocode text, using the
// scratchblocks library (the same tool the Scratch Wiki itself uses to draw
// blocks) rather than hand-drawn or screenshotted artwork, so every block's
// shape, color, and icon matches what a student would see snapping these
// together in the real Scratch editor.
const sprites = [
  {
    name: "Stage (backdrop)  (hosts shared game-state scripts)",
    note: "See the companion _Script document's own note on why shared state lives on the Stage rather than a separate \"game manager\" sprite - Scratch has no empty/logic-only object type, so the Stage itself is this project's closest equivalent.",
    scripts: [
`when green flag clicked
set [game started?] to (0)
set [game active?] to (0)
set [has won?] to (0)
set [has lost?] to (0)
set [score] to (0)
set [lives] to (3)
set [wave] to (1)
set [enemies remaining] to (5)
set [wave message timer] to (0)
broadcast [show title screen v]
reset timer`,
`when I receive [start game v]
set [game started?] to (1)
set [game active?] to (1)
play sound [game start v] until done
broadcast [spawn wave v]`,
`when I receive [enemy killed v]
change [score] by (last kill points)
change [enemies remaining] by (-1)
if <(enemies remaining) = (0)> then
broadcast [wave cleared v]
end`,
`when I receive [enemy escaped v]
change [lives] by (-1)
change [enemies remaining] by (-1)
if <not <(lives) > (0)>> then
set [has lost?] to (1)
set [game active?] to (0)
reset timer
play sound [game over v] until done
else
if <(enemies remaining) = (0)> then
broadcast [wave cleared v]
else
play sound [life lost v] until done
end
end`,
`when I receive [wave cleared v]
if <(wave) = (total waves)> then
set [has won?] to (1)
set [game active?] to (0)
reset timer
play sound [win v] until done
else
change [wave] by (1)
set [enemies remaining] to ((4) + (wave))
set [wave message timer] to (1)
play sound [wave clear v] until done
broadcast [spawn wave v]
end`,
`forever
if <(wave message timer) > (0)> then
wait (0.02) seconds
change [wave message timer] by (-0.02)
end
end`,
`when I receive [reset game v]
broadcast [clear enemies v] and wait
broadcast [reset shields v] and wait
broadcast [reset formation v] and wait
set [score] to (0)
set [lives] to (3)
set [wave] to (1)
set [enemies remaining] to ((4) + (wave))
set [wave message timer] to (0)
set [has won?] to (0)
set [has lost?] to (0)
set [game active?] to (1)
reset timer
broadcast [spawn wave v]`,
`when key [r v] pressed
if <not <(game active?) = (1)>> then
if <<(has won?) = (1)> or <(has lost?) = (1)>> then
broadcast [reset game v]
end
end`,
    ],
  },
  {
    name: "Sprite: Player",
    note: "Costumes: player-default, player-up, player-down, player-left, player-right (see the _Script document for the full costume/sound asset list).",
    scripts: [
`when green flag clicked
go to x: (0) y: (-130)
switch costume to [player-default v]
set [fire cooldown] to (0)
show`,
`forever
if <not <(game active?) = (1)>> then
else
if <key [right arrow v] pressed?> then
change x by (move speed)
switch costume to [player-right v]
end
if <key [left arrow v] pressed?> then
change x by ((0) - (move speed))
switch costume to [player-left v]
end
if <key [up arrow v] pressed?> then
change y by (move speed)
switch costume to [player-up v]
end
if <key [down arrow v] pressed?> then
change y by ((0) - (move speed))
switch costume to [player-down v]
end
if <(x position) > (x boundary)> then
set x to (x boundary)
end
if <(x position) < ((0) - (x boundary))> then
set x to ((0) - (x boundary))
end
if <(y position) > (y boundary)> then
set y to (y boundary)
end
if <(y position) < ((0) - (y boundary))> then
set y to ((0) - (y boundary))
end
change [fire cooldown] by (-0.02)
if <<key [space v] pressed?> and <not <(fire cooldown) > (0)>>> then
if <(game started?) = (1)> then
create clone of [Bullet v]
set [fire cooldown] to (fire cooldown max)
play sound [shoot v]
end
end
end
wait (0.02) seconds
end`,
`when I receive [rapid fire activated v] // from PowerUp's own Collision check - see that sprite's note
set [rapid fire original] to (fire cooldown max)
set [fire cooldown max] to (0.05)
wait (5) seconds
set [fire cooldown max] to (rapid fire original)`,
    ],
  },
  {
    name: "Sprite: Bullet  (clone-based)",
    note: "",
    scripts: [
`when I start as a clone
go to (Player v)
change y by (bullet y offset)
set [move speed] to (10)
set [flash timer] to (0.1)
switch costume to [bullet-flash v]
show`,
`forever
change y by (move speed)
if <(y position) > (190)> then
delete this clone
end
if <(flash timer) > (0)> then
change [flash timer] by (-0.02)
if <not <(flash timer) > (0)>> then
switch costume to [bullet-normal v]
end
end
if <touching [Enemy v]?> then
broadcast [bullet hit v] and wait
delete this clone
end
wait (0.02) seconds
end`,
    ],
  },
  {
    name: "Sprite: Enemy  (clone-based - the ORIGINAL copy also acts as the formation referee)",
    note: "See the _Script document's extended architecture note on why one never-cloned, always-hidden copy of this sprite has to referee the shared formation direction/speed - Scratch has no \"loop over every clone\" block the way GameMaker's with(obj_enemy){...} does.",
    scripts: [
`when I start as a clone
set [being destroyed?] to (0)
show`,
`forever
if <not <(game active?) = (1)>> then
else
if <(is bonus?) = (1)> then
change x by ((bonus direction) * ((formation speed) * (1.8)))
if <<(x position) > (230)> or <(x position) < (-230)>> then
set [bonus direction] to ((bonus direction) * (-1))
change y by (0 - (formation step down))
if <(x position) > (230)> then
set x to (230)
end
if <(x position) < (-230)> then
set x to (-230)
end
end
else
if <(formation active?) = (1)> then
set [predicted x] to ((x position) + ((formation direction) * (formation speed)))
if <<(predicted x) > (230)> or <(predicted x) < (-230)>> then
broadcast [formation hit edge v]
change y by (formation step down)
else
change x by ((formation direction) * (formation speed))
end
else
change y by (0 - (speed))
end
end
if <(y position) < (-180)> then
broadcast [enemy escaped v]
delete this clone
end
if <touching [Bullet v]?> then
if <not <(being destroyed?) = (1)>> then
set [being destroyed?] to (1)
set [last kill points] to (point value)
create clone of [Explosion v]
play sound [hit v]
broadcast [enemy killed v]
switch costume to [enemy-flash v]
wait (0.03) seconds
switch costume to [enemy-normal v]
wait (0.03) seconds
switch costume to [enemy-flash v]
wait (0.04) seconds
delete this clone
end
end
end
wait (0.02) seconds
end`,
`when green flag clicked // runs ONLY on the original - never fires for a clone
set [am I the original?] to (1)
go to x: (0) y: (-500)
hide`,
`forever // ORIGINAL copy only - the formation referee
if <(am I the original?) = (1)> then
set [formation active?] to <((wave) mod (2)) = (0)>
set [formation edge flipped this tick?] to (0)
end
wait (0.02) seconds
end`,
`when I receive [formation hit edge v] // raised by whichever clone notices the edge first this tick
if <not <(formation edge flipped this tick?) = (1)>> then
set [formation edge flipped this tick?] to (1)
set [formation direction] to ((formation direction) * (-1))
end`,
`when I receive [reset formation v]
if <(am I the original?) = (1)> then
set [formation direction] to (1)
set [formation speed] to (15)
end`,
`when I receive [clear enemies v]
delete this clone // harmless on the original - "delete this clone" silently does nothing when called on a non-clone`,
    ],
  },
  {
    name: "Sprite: Explosion  (clone-based)",
    note: "",
    scripts: [
`when I start as a clone
go to (Enemy v)
switch costume to [explosion-1 v]
show
switch costume to [explosion-2 v]
wait (0.15) seconds
switch costume to [explosion-3 v]
wait (0.15) seconds
delete this clone`,
    ],
  },
  {
    name: "Sprite: Shield  (duplicated x3 in the sprite list - Shield1/Shield2/Shield3 - NOT clones)",
    note: "See the _Script document's note on why these are 3 permanently duplicated sprites rather than 3 clones of one sprite.",
    scripts: [
`when green flag clicked
set [hits remaining] to (3)
set [broken?] to (0)
switch costume to [shield-full v]
show`,
`forever
if <not <(broken?) = (1)>> then
if <touching [Enemy v]?> then
broadcast [shield absorbed hit v] and wait
change [hits remaining] by (-1)
if <(hits remaining) = (2)> then
switch costume to [shield-damaged v]
end
if <(hits remaining) = (1)> then
switch costume to [shield-critical v]
end
if <not <(hits remaining) > (0)>> then
set [broken?] to (1)
hide
end
end
end
wait (0.02) seconds
end`,
`when I receive [shield absorbed hit v]
if <touching [Enemy v]?> then
set [last kill points] to (0)
broadcast [enemy killed v]
end`,
`when I receive [reset shields v]
set [hits remaining] to (3)
set [broken?] to (0)
switch costume to [shield-full v]
show`,
    ],
  },
  {
    name: "Sprite: PowerUp  (clone-based)",
    note: "The spawn timer lives on this sprite's own ORIGINAL copy, same referee trick as Enemy's formation logic.",
    scripts: [
`when green flag clicked // ORIGINAL copy only
set [am I the original?] to (1)
go to x: (0) y: (-500)
hide
set [time until next] to (pick random (2) to (8))`,
`forever // ORIGINAL copy only - spawn timer
if <<(am I the original?) = (1)> and <(game active?) = (1)>> then
change [time until next] by (-0.02)
if <not <(time until next) > (0)>> then
create clone of [myself v]
set [time until next] to (pick random (2) to (8))
end
end
wait (0.02) seconds
end`,
`when I start as a clone
go to x: (pick random (-230) to (230)) y: (170)
set [fall speed] to (3)
show`,
`forever // clone only
change y by (0 - (fall speed))
if <(y position) < (-190)> then
delete this clone
end
if <touching [Player v]?> then
broadcast [rapid fire activated v]
delete this clone
end
wait (0.02) seconds
end`,
    ],
  },
  {
    name: "Sprite: Banner  (title / win / lose / wave-message text)",
    note: "Costumes: title, win, lose, wave-message (see the _Script document's note on why wave-message is the one state set with a \"say\" block instead of a dedicated costume).",
    scripts: [
`when green flag clicked
switch costume to [title v]
set [ghost v] effect to (100)
show`,
`when I receive [show title screen v]
switch costume to [title v]
show
repeat (25)
change [ghost v] effect by (-4)
wait (0.02) seconds
end`,
`when I receive [start game v]
hide`,
`when I receive [wave cleared v]
if <not <(has won?) = (1)>> then
say (join [Wave ] (wave)) for (1) seconds
end`,
`when I receive [reset game v]
hide`,
    ],
  },
];

(async () => {
  // Scripts are rendered and inserted sequentially (not in parallel) - the
  // renderer reuses one headless-browser instance across calls, so this
  // keeps things simple and avoids any shared-state race between renders.
  const finalChildren = [
    ...brand.titleBlock("Scratch - Complete Project Blocks (Visual)", "Semester 1 Capstone - First Draft, Code Complete Target"),
    p("This is the VISUAL companion to the Scratch_Complete_Codebase_Script document - the exact same scripts, sprite for sprite and script for script, rendered as real Scratch block images instead of block-pseudocode text. Every block's shape, color, and icon below matches what you'd see snapping these together in the actual Scratch editor (rendered with scratchblocks, the same open-source tool the official Scratch Wiki itself uses to draw blocks)."),
    p("Use this document to see what the finished project should actually LOOK like in the editor; use the companion _Script document when you want something easy to read top-to-bottom, search, or compare line-by-line against the Unity/Godot/GameMaker versions. Both documents describe the identical design - see the _Script document for the full prose explanation of every architecture decision (why broadcasts carry no parameters, why the Enemy sprite's original copy referees the formation, and so on); this document keeps that explanation brief and focuses on the pictures.", { italics: true, color: "555555" }),
    p("This is a FIRST DRAFT, not yet play-tested - see the _Script document for the full disclaimer.", { bold: true }),
    p("Every block in this document is drawn at the same standard size throughout - nothing here is scaled up or down to fit a page. When a script is too long to print in one piece, it's cut at a clean boundary (never through the middle of an if/else or a loop) and continued using a CONNECTOR block: a white block with a light grey diagonal hatch, labeled with a short, meaningful tag like ENEMY-A. The same label closes the block where the content was cut and opens the block where it picks back up again right after - the same idea as a connector in a flowchart, carried into Scratch's own block shapes.", { italics: true, color: "555555" }),
  ];

  // Short, meaningful, all-caps hint used to build each connector's label
  // (e.g. "ENEMY-A") - just the sprite's own short name, so a connector
  // found anywhere in the document says at a glance which sprite it belongs
  // to, not just an arbitrary document-wide letter.
  function spriteHint(name) {
    const m = name.replace(/^Sprite:\s*/, "").match(/^[A-Za-z0-9]+/);
    return (m ? m[0] : "X").toUpperCase();
  }

  for (const s of sprites) {
    finalChildren.push(h2(s.name));
    if (s.note) finalChildren.push(p(s.note, { italics: true, color: "555555" }));
    const hint = spriteHint(s.name);
    for (const code of s.scripts) {
      console.log("rendering a script for", s.name.slice(0, 30), "...");
      finalChildren.push(...(await blockImages(code, hint)));
    }
  }

  const doc = new Document({
    numbering: numberingConfig,
    styles: brand.stylesBlock,
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      headers: { default: brand.pageHeader("Complete Codebase - Scratch (Visual)") },
      footers: { default: brand.pageFooter() },
      children: finalChildren,
    }]
  });

  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync("Scratch_Complete_Codebase.docx", buffer);
  console.log("done");
})().catch(e => { console.error("BUILD FAILED:", e); process.exit(1); });
