import cairosvg, math, html as _html, sys

# First-Run Test Plan fix: "--bw" produces a black-and-white variant of every
# diagram below (filenames suffixed "_bw") for the Test Plan / Complete
# Codebase package, which gets printed a lot more than it's viewed on screen -
# navy/gold stays the default for slides and other lesson materials, which
# don't get reprinted every run. Every color used anywhere below is one of
# these module-level names (no color literal is hardcoded past this point),
# so the two palettes are the only thing that differs between the two runs.
BW = "--bw" in sys.argv
SUFFIX = "_bw" if BW else ""
if BW:
    NAVY = "#3a3a3a"; EDGE = "#1a1a1a"; GOLD = "#d9d9d9"; GOLDEDGE = "#555555"
    WHITE = "#ffffff"; MUTE = "#555555"; LIGHT = "#eeeeee"
    NAVY2 = "#222222"; DIATEXT = "#222222"
else:
    NAVY = "#16305c"; EDGE = "#0f2c52"; GOLD = "#e8c25a"; GOLDEDGE = "#a97e1f"
    WHITE = "#ffffff"; MUTE = "#555555"; LIGHT = "#cfe0f4"
    NAVY2 = "#1c4a86"; DIATEXT = "#3a2d0a"

def esc(t):
    return _html.escape(str(t), quote=False)

# ---------------------------------------------------------------- primitives
def arrow_down(x, y1, y2, color=NAVY):
    return (f'<path d="M{x},{y1} L{x},{y2-2}" stroke="{color}" stroke-width="4" fill="none"/>'
            f'<path d="M0,0 L-10,-4 L-10,4 Z" fill="{color}" transform="translate({x},{y2}) rotate(90)"/>\n')
def arrow_right(x1, x2, y, color=NAVY):
    return (f'<path d="M{x1},{y} L{x2-8},{y}" fill="none" stroke="{color}" stroke-width="4"/>'
            f'<path d="M0,0 L-10,-4 L-10,4 Z" fill="{color}" transform="translate({x2},{y}) rotate(0)"/>\n')
def box(x, y, w, h, title, lines, sub=None, fill=NAVY, titlecolor="#f4f0e6", bodycolor=LIGHT):
    s = f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="10" fill="{fill}" stroke="{EDGE}" stroke-width="2.5"/>\n'
    s += f'<text x="{x+w/2}" y="{y+22}" text-anchor="middle" font-family="Arial" font-size="14" font-weight="bold" fill="{titlecolor}">{esc(title)}</text>\n'
    yy = y + 40
    for l in lines:
        s += f'<text x="{x+w/2}" y="{yy}" text-anchor="middle" font-family="Consolas, monospace" font-size="11.5" fill="{bodycolor}">{esc(l)}</text>\n'; yy += 18
    if sub:
        s += f'<text x="{x+w/2}" y="{yy}" text-anchor="middle" font-family="Arial" font-size="10.5" fill="{bodycolor}" font-style="italic">{esc(sub)}</text>\n'
    return s
def diamond(cx, y, w, h, l1, l2=None):
    s = f'<polygon points="{cx},{y} {cx+w/2},{y+h/2} {cx},{y+h} {cx-w/2},{y+h/2}" fill="{GOLD}" stroke="{GOLDEDGE}" stroke-width="2.5"/>\n'
    if l2:
        s += f'<text x="{cx}" y="{y+h/2-2}" text-anchor="middle" font-family="Arial" font-size="13" font-weight="bold" fill="{DIATEXT}">{esc(l1)}</text>\n'
        s += f'<text x="{cx}" y="{y+h/2+15}" text-anchor="middle" font-family="Consolas, monospace" font-size="12" fill="{DIATEXT}">{esc(l2)}</text>\n'
    else:
        s += f'<text x="{cx}" y="{y+h/2+4}" text-anchor="middle" font-family="Arial" font-size="13" font-weight="bold" fill="{DIATEXT}">{esc(l1)}</text>\n'
    return s
def label(x, y, t, anchor="middle"):
    return f'<text x="{x}" y="{y}" text-anchor="{anchor}" font-family="Arial" font-size="12" fill="{MUTE}" font-style="italic">{esc(t)}</text>\n'
def start(cx, cy):
    return f'<circle cx="{cx}" cy="{cy}" r="12" fill="{NAVY}"/>\n'
def end(cx, cy):
    return f'<circle cx="{cx}" cy="{cy}" r="14" fill="{WHITE}" stroke="{NAVY}" stroke-width="3"/><circle cx="{cx}" cy="{cy}" r="7" fill="{NAVY}"/>\n'
def head(W, H, title, sub):
    return (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {W} {H}" width="{W}" height="{H}">\n<rect width="{W}" height="{H}" fill="#ffffff"/>\n'
            f'<text x="{W/2}" y="40" text-anchor="middle" font-family="Georgia, \'Times New Roman\', serif" font-size="21" font-weight="bold" fill="{NAVY2}">{esc(title)}</text>\n'
            f'<text x="{W/2}" y="62" text-anchor="middle" font-family="Arial" font-size="13" fill="#888888" font-style="italic">{esc(sub)}</text>\n')
def foot(W, H, lines):
    s = ""; y = H - 22 * len(lines) - 36
    for l in lines:
        s += f'<text x="{W/2}" y="{y}" text-anchor="middle" font-family="Arial" font-size="13.5" fill="{MUTE}" font-style="italic">{esc(l)}</text>\n'; y += 20
    s += f'<text x="{W/2}" y="{H-14}" text-anchor="middle" font-family="Georgia, \'Times New Roman\', serif" font-size="12" fill="{GOLDEDGE}" font-style="italic">VIDEO GAME CREATION</text></svg>'
    return s
def save(name, svg, width=1100):
    open(name + SUFFIX + ".svg", "w").write(svg)
    cairosvg.svg2png(bytestring=svg.encode(), write_to=name + SUFFIX + ".png", output_width=width)

# Self-loop arrow (for "keep waiting" cycles back to the same diamond).
# Takes the SAME (cx, y, w, h) as the diamond() call it belongs to, so the
# loop's anchor is computed from the diamond's actual left vertex (cx-w/2,
# y+h/2) rather than guessed - it leaves that point, loops out, and lands
# back ON that same point with a clearly visible arrowhead.
def self_loop(cx, y, w, h, text):
    vx, vy = cx - w / 2, y + h / 2
    y_top, y_bot = vy - 18, vy + 18
    cp2x, cp2y = vx - 85, y_bot + 28  # second control point - the end tangent is (end - cp2)
    s = (f'<path d="M{vx},{y_top} C{vx-85},{y_top-28} {cp2x},{cp2y} {vx},{y_bot}" '
         f'fill="none" stroke="{NAVY}" stroke-width="3"/>\n')
    # arrowhead rotation computed from the curve's real end tangent (vx-cp2x,
    # y_bot-cp2y), not a hand-guessed constant - that guessed constant was
    # off by well over 90 degrees, which is the "turned arrow head" bug.
    tang = math.degrees(math.atan2(y_bot - cp2y, vx - cp2x))
    s += f'<path d="M0,0 L-13,-5 L-10,5 Z" fill="{NAVY}" transform="translate({vx},{y_bot}) rotate({tang})"/>\n'
    s += label(vx - 100, vy + 5, text, anchor="end")
    return s

# -------------------------------------------------- generic connector lines
def rect_edge(bx, by, bw, bh, tx, ty):
    cx, cy = bx + bw/2, by + bh/2
    dx, dy = tx - cx, ty - cy
    if dx == 0 and dy == 0: return cx, cy
    cands = []
    if dx != 0: cands.append(abs((bw/2) / dx))
    if dy != 0: cands.append(abs((bh/2) / dy))
    s = min(cands)
    return cx + dx * s, cy + dy * s
def aggregation(a, b, text=None, label_off=(0, 0)):
    """UML aggregation: a plain structural line with an open (unfilled)
    diamond at the OWNER's end - GameManager holds a reference to
    EnemySpawner (the 'spawner' field), so this is the one true 'has-a'
    between two of these 12 scripts. Deliberately NOT built on conn(): no
    arrowhead, no bend - aggregation is a static fact about the class's
    fields, not a runtime call, so the line is as plain as the relationship."""
    ax, ay, aw, ah = a; bx, by, bw, bh = b
    acx, acy = ax + aw/2, ay + ah/2
    bcx, bcy = bx + bw/2, by + bh/2
    mx, my = (acx + bcx) / 2, (acy + bcy) / 2
    x1, y1 = rect_edge(ax, ay, aw, ah, mx, my)
    x2, y2 = rect_edge(bx, by, bw, bh, mx, my)
    ang = math.degrees(math.atan2(y2 - y1, x2 - x1))
    s = f'<path d="M{x1},{y1} L{x2},{y2}" stroke="{NAVY}" stroke-width="2.5" fill="none"/>\n'
    dw, dh = 20, 12
    s += (f'<polygon points="{dw/2},0 0,{-dh/2} {-dw/2},0 0,{dh/2}" fill="#ffffff" stroke="{NAVY}" '
          f'stroke-width="2.2" transform="translate({x1},{y1}) rotate({ang})"/>\n')
    if text:
        lx, ly = mx + label_off[0], my + label_off[1]
        w = 6.3 * len(text) + 10
        s += f'<rect x="{lx-w/2}" y="{ly-9}" width="{w}" height="15" fill="#ffffff" opacity="0.88"/>\n'
        s += f'<text x="{lx}" y="{ly+3}" text-anchor="middle" font-family="Arial" font-size="10.5" fill="#333333">{esc(text)}</text>\n'
    return s

def self_loop_box(rect, text, gap=50, h=55):
    """Self-loop for a stateBox/classBox rect (as opposed to self_loop()'s
    diamond): anchors at two points on the box's TOP edge straddling its
    center, arcs up and back down into the box so the loop visibly starts
    and ends on the box border rather than degenerating through its center."""
    x, y, bw, bh = rect
    cx = x + bw / 2
    x1, x2 = cx - gap / 2, cx + gap / 2
    s = (f'<path d="M{x1},{y} C{x1},{y-h} {x2},{y-h} {x2},{y}" '
         f'fill="none" stroke="{NAVY}" stroke-width="2.5"/>\n')
    s += f'<path d="M0,0 L-13,-5 L-10,5 Z" fill="{NAVY}" transform="translate({x2},{y}) rotate(90)"/>\n'
    s += label(cx, y - h - 8, text)
    return s

def conn(a, b, text=None, dashed=False, color=NAVY, bend=0, label_off=(0, 0)):
    bx_, by_ = (bend, bend) if not isinstance(bend, tuple) else bend
    ax, ay, aw, ah = a; bx, by, bw, bh = b
    acx, acy = ax + aw/2, ay + ah/2
    bcx, bcy = bx + bw/2, by + bh/2
    # Control point estimated from the straight-line center-to-center midpoint
    # plus the requested bend. Both box-edge crossings are then aimed AT this
    # control point (not at the other box's center) - for a strongly bent
    # curve those two targets can point in very different directions, and
    # aiming at the center was what let curves clip into a box at the wrong
    # angle and left arrowheads rotated to not match the curve's real
    # approach (sometimes landing just inside a box, invisible against its
    # own fill color).
    mx, my = (acx + bcx) / 2 + bx_, (acy + bcy) / 2 + by_
    x1, y1 = rect_edge(ax, ay, aw, ah, mx, my)
    x2, y2 = rect_edge(bx, by, bw, bh, mx, my)
    dash = ' stroke-dasharray="7,5"' if dashed else ''
    s = f'<path d="M{x1},{y1} Q{mx},{my} {x2},{y2}" fill="none" stroke="{color}" stroke-width="2.5"{dash}/>\n'
    # arrowhead angle from the quadratic's true end tangent (2*(P2-P1))
    tang = math.degrees(math.atan2(y2 - my, x2 - mx))
    s += f'<path d="M0,0 L-11,-5 L-11,5 Z" fill="{color}" transform="translate({x2},{y2}) rotate({tang})"/>\n'
    if text:
        text = text.replace("\n", " ")
        # Label at the curve's TRUE midpoint (t=0.5 on the quadratic), not
        # the raw control point - for a big bend the control point sits well
        # off the actual curve, which is what sent labels drifting far to
        # the left/right of the line they were meant to describe.
        tx = 0.25 * x1 + 0.5 * mx + 0.25 * x2 + label_off[0]
        ty = 0.25 * y1 + 0.5 * my + 0.25 * y2 + label_off[1]
        w = 6.3 * len(text) + 10
        s += f'<rect x="{tx-w/2}" y="{ty-9}" width="{w}" height="15" fill="#ffffff" opacity="0.88"/>\n'
        s += f'<text x="{tx}" y="{ty+3}" text-anchor="middle" font-family="Arial" font-size="10.5" fill="#333333">{esc(text)}</text>\n'
    return s

# ============================================================================
# CLASS DIAGRAM - one diagram, all 12 scripts, COMPLETE field and method
# lists (this is the final wrap-up deliverable, not a lesson-stage teaching
# diagram - every member in the Complete Codebase is represented here).
# ============================================================================
# Width is auto-fit to the longest line (title/field/method) so boxes hold
# only as much empty space as their own content needs - no oversized boxes
# for connector labels to land inside unnoticed.
def class_box_w(title, fields, methods, min_w=250):
    charW = 8.0  # approx monospace advance width at font-size 12
    longest = max([len(title) * 1.5] + [len(f) for f in fields] + [len(m) for m in methods] + [10])
    return max(min_w, longest * charW + 32)

def classBox(x, y, title, fields, methods, min_w=250):
    lineH = 19
    headH = 34
    w = class_box_w(title, fields, methods, min_w)
    fieldsH = 11 + lineH * max(len(fields), 1)
    methodsH = 11 + lineH * max(len(methods), 1)
    h = headH + fieldsH + methodsH
    s = f'<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="{NAVY}" stroke="{EDGE}" stroke-width="2.5"/>\n'
    s += f'<text x="{x+w/2}" y="{y+23}" text-anchor="middle" font-family="Arial" font-size="16.5" font-weight="bold" fill="#f4f0e6">{esc(title)}</text>\n'
    yy = y + headH
    # Dividers in a visibly lighter tone than the navy fill - EDGE was nearly
    # invisible against NAVY, which was the "no dividers" complaint.
    s += f'<line x1="{x}" y1="{yy}" x2="{x+w}" y2="{yy}" stroke="#6f87ad" stroke-width="1.6"/>\n'
    ty = yy + 14
    for f in fields:
        s += f'<text x="{x+10}" y="{ty}" font-family="Consolas, monospace" font-size="12" fill="{LIGHT}">{esc(f)}</text>\n'; ty += lineH
    yy2 = yy + fieldsH
    s += f'<line x1="{x}" y1="{yy2}" x2="{x+w}" y2="{yy2}" stroke="#6f87ad" stroke-width="1.6"/>\n'
    ty = yy2 + 14
    for m in methods:
        s += f'<text x="{x+10}" y="{ty}" font-family="Consolas, monospace" font-size="12" fill="{LIGHT}">{esc(m)}</text>\n'; ty += lineH
    return s, (x, y, w, h)

W = 2200
MARGIN = 60
COL_GAP = 85
ROW_GAP = 75
s_body = ""
rects = {}
cursor_y = [96]  # cursor_y[0] = top of next row to lay out

def row(items):
    """Lay out a list of (name, title, fields, methods) left-to-right, each
    box auto-sized to its own content, evenly spaced across the row; advance
    the row cursor by the tallest box in the row plus a gap."""
    y = cursor_y[0]
    widths = [class_box_w(title, fields, methods) for (_, title, fields, methods) in items]
    total_w = sum(widths) + COL_GAP * (len(items) - 1)
    x = MARGIN + max(0, (W - 2 * MARGIN - total_w) / 2)  # center the row, never negative
    max_h = 0
    for (name, title, fields, methods), w in zip(items, widths):
        svg, rect = classBox(x, y, title, fields, methods)
        rects[name] = rect
        global s_body
        s_body += svg
        max_h = max(max_h, rect[3])
        x += w + COL_GAP
    cursor_y[0] = y + max_h + ROW_GAP

# ---- Row 0: GameManager alone (by far the largest class - shared game state
# everything else reads from or reports to - gets its own row rather than
# being squeezed beside two much smaller classes).
row([("GM", "GameManager",
    ["+static int    enemiesRemaining = 5", "+static bool   hasWon = false", "+static bool   hasLost = false",
     "+static bool   gameActive = false", "+static bool   gameStarted = false", "+static int    lives = 3",
     "+static int    score = 0", "+static int    wave = 1", "+static int    totalWaves = 3",
     "+static bool   nextWaveRequested = false", "+static float  waveMessageTimeLeft = 0f",
     "+static int    startFrame = -1", "+static float  winLoseStartTime = -1f",
     "+static float  titleStartTime = -1f", "+static GameManager instance", "+EnemySpawner  spawner",
     "+FormationController formationController", "+AudioClip     lifeLostSound",
     "+AudioClip     gameOverSound", "+AudioClip     gameStartSound", "+AudioClip     winSound",
     "+AudioClip     waveClip"],
    ["Awake()", "Start()", "Update()", "+static RegisterKill()", "+static RegisterKill(int points)",
     "+static RegisterEscape()", "-static WaveCleared()", "+ResetGame()", "OnGUI()"])])

# ---- Row 1: EnemySpawner, HUD, Player
row([
    ("ES", "EnemySpawner", ["-GameObject enemyPrefab"], ["+ClearEnemies()", "+SpawnEnemies()"]),
    ("HUD", "HUD", ["+Text scoreText", "+Text livesText", "+Text waveText"], ["Update()"]),
    ("PL", "Player",
        ["-GameObject  bulletPrefab", "-float       fireCooldownMax = 0.2f", "-float       fireCooldown = 0f",
         "-float       bulletYOffset = 0.7f", "-AudioSource audioSrc"],
        ["Update()", "+ActivateRapidFire(float duration)", "-RapidFireRoutine(float duration)"]),
])

# ---- Row 2: Shield, Enemy, Bullet - Shield and Bullet sit on either side of
# Enemy because both "destroy" it (same row = a short, direct connector
# instead of the long diagonal this had when Shield lived two rows away).
row([
    ("SH", "Shield",
        ["+int            hitsRemaining = 3", "+SpriteRenderer spriteRenderer", "+Color[]        damageColors",
         "-int            startingHits", "-Color          startingColor"],
        ["Start()", "OnTriggerEnter2D(Collider2D other)", "+ResetShield()"]),
    ("EN", "Enemy",
        ["+float          speed = 1.5f", "+int            pointValue = 10", "+bool           isBonus = false",
         "+int            bonusDirection = 1",
         "+GameObject     explosionPrefab",
         "+SpriteRenderer spriteRenderer", "+Sprite         flashSprite", "+Sprite         normalSprite"],
        ["Start()", "Update()", "+HandleHit() : IEnumerator"]),
    ("BU", "Bullet",
        ["+float     speed = 6f", "+AudioClip hitSound", "-float     flashTimer"],
        ["Start()", "Update()", "OnTriggerEnter2D(Collider2D other)"]),
])

# ---- Row 3: PlayerMovement, Explosion, PowerUpSpawner - Explosion sits in
# the middle column, directly under Enemy (which creates it), so that edge
# is now a plain vertical drop instead of a diagonal. PlayerMovement and
# PowerUpSpawner have no edges into this row at all, so their column
# placement is free - they just take the two leftover slots.
row([
    ("PM", "PlayerMovement",
        ["-Sprite spriteDefault", "-Sprite spriteLeft", "-Sprite spriteRight", "-Sprite spriteUp", "-Sprite spriteDown",
         "-SpriteRenderer sr", "-AudioSource    walkingBeep", "-float xBoundary = 8f", "-float yBoundary = 4.5f",
         "-float blinkTime = 0f", "-float speed = 3f"],
        ["Start()", "Update()"]),
    ("EX", "Explosion", [], ["Start()", "-Update()"]),
    ("PUS", "PowerUpSpawner",
        ["-GameObject powerUpPrefab", "-float      minInterval = 8f", "-float      maxInterval = 15f",
         "-float      timeUntilNext"],
        ["Start()", "Update()"]),
])

# ---- Row 4: PowerUp, FormationController
row([
    ("PU", "PowerUp", ["+float fallSpeed = 1f"], ["Update()", "OnTriggerEnter2D(Collider2D other)"]),
    ("FC", "FormationController",
        ["+static bool formationModeActive => wave % 2 == 0", "-float moveSpeed = 3f",
         "-float speedRampPerEdge = 1.2f", "-float bonusSpeedMultiplier = 1.8f",
         "-float stepDown = 0.5f",
         "-float xBoundary = 8f", "-int   direction = 1", "-float startingMoveSpeed"],
        ["Start()", "Update()", "+ResetFormation()"]),
])

H = cursor_y[0] + 110

s = head(W, H, "Kestrel Watch - Class Diagram", "Every script in the Complete Codebase, with every field and method - the full picture, not a trimmed teaching version")
s += s_body

# Only genuine STATIC/STRUCTURAL relationships belong on a class diagram -
# inheritance, aggregation, composition, association. Everything this
# diagram used to show beyond that (RegisterKill(), destroys on hit, reads
# score/lives/wave, ActivateRapidFire(5f), and so on) was a RUNTIME call,
# which is what the Activity Diagrams are for - that's the diagram type UML
# reserves for behavior, and this project's cross-reference table already
# maps every one of those calls to its Activity Diagram and Test Plan
# section. Grep of every class's field list turns up two typed references
# from one of these 12 scripts to another - GameManager.spawner (an
# EnemySpawner) and, as of the First-Run Test Plan fixes, GameManager.
# formationController (a FormationController, added so ResetGame() can undo
# that script's own speed escalation on restart). spawner is the one
# aggregation drawn as a line below - formationController is noted in the
# footer instead of drawn the same way, since GameManager and
# FormationController sit three rows apart and a straight line between them
# would cut across every box in between. The other four edges are
# dependencies: a class that holds a prefab field whose sole purpose is to
# Instantiate() that other class's type.
s += aggregation(rects["GM"], rects["ES"], "spawner", label_off=(-55, -8))
s += conn(rects["ES"], rects["EN"], "«creates»", dashed=True, bend=(0, 20))
s += conn(rects["EN"], rects["EX"], "«creates»", dashed=True)
s += conn(rects["PL"], rects["BU"], "«creates»", dashed=True, bend=(55, 0))
s += conn(rects["PUS"], rects["PU"], "«creates»", dashed=True, bend=(-20, 24))

s += foot(W, H, [
    "Open diamond = aggregation (holds a reference as a field). Dashed arrow = dependency - «creates» (Instantiate()s that prefab at runtime).",
    "GameManager also aggregates FormationController (field: formationController) - not drawn as a line above; the two sit too far apart on this layout for a clean one.",
    "Method calls, event handling, and other runtime behavior are deliberately NOT shown here - see the Activity Diagrams and the cross-reference table for how these classes actually talk to each other.",
])
save("diagram_class_kestrelwatch", s, width=2200)

# ============================================================================
# ACTIVITY DIAGRAMS
# ============================================================================

# ---- A1: Title & Start -----------------------------------------------------
W, H = 900, 760
s = head(W, H, "Activity - Title Screen & Start", "GameManager.OnGUI() / Start(), Player.cs's fire guard")
s += start(450, 94) + arrow_down(450, 106, 132)
s += box(190, 134, 520, 60, "TITLE SCREEN SHOWING", ["GameManager.OnGUI(): \"Kestrel Watch\"", "\"Press SPACE to begin your watch\" - centered, fades in over 0.5s"])
s += arrow_down(450, 194, 224)
s += diamond(450, 226, 320, 92, "Space key pressed", "this frame?")
s += self_loop(450, 226, 320, 92, "No - keep waiting")
s += arrow_down(450, 318, 350) + label(470, 338, "Yes", anchor="start")
s += box(170, 352, 560, 118, "START THE RUN", ["gameActive = true", "startFrame = Time.frameCount  (Player.cs checks this so the", "  very press that starts the game can't also fire a bullet)", "play Game Start Sound"])
s += arrow_down(450, 470, 500)
s += box(190, 502, 520, 56, "EnemySpawner.SpawnEnemies() - Wave 1", ["5 enemies placed - see the Wave Spawn activity diagram"])
s += arrow_down(450, 558, 588)
s += end(450, 602)
s += foot(W, H, [
    "GDD: Core Gameplay (\"title screen\" stretch feature). Test Plan: Section 1, rows 20-22.",
])
save("diagram_activity_title_start", s, width=1000)

# ---- A2: Wave Spawn ---------------------------------------------------------
W, H = 1020, 900
s = head(W, H, "Activity - Spawning a Wave", "EnemySpawner.SpawnEnemies() - called at game start and after every wave clears")
s += start(510, 94) + arrow_down(510, 106, 132)
s += box(230, 134, 560, 56, "SpawnEnemies() CALLED", ["enemiesRemaining = 4 + wave   (count grows each wave)"])
s += arrow_down(510, 190, 218)
s += diamond(510, 220, 300, 90, "wave % 2 == 0", "(even wave)?")
s += box(690, 234, 300, 76, "FORMATION MODE", ["FormationController.formationModeActive", "= true - enemies march together"])
s += arrow_right(670, 688, 262) + label(700, 224, "Yes")
s += arrow_down(510, 310, 338) + label(460, 330, "No")
s += box(210, 340, 600, 60, "LANE MODE (the default)", ["each enemy descends independently down its own lane"])
s += arrow_down(510, 400, 430)
s += box(160, 432, 700, 122, "PER-ENEMY SETUP (every enemy, either mode)", ["color striped red/pink by spawn order (enemyIndex % 2)", "pointValue = Random.Range(5, 16)", "speed *= Random.Range(0.75, 1.3) in Enemy.Start() - lane mode only,", "  skipped in formation mode since FormationController drives movement"])
s += arrow_down(510, 554, 584)
s += diamond(510, 586, 340, 96, "last enemy in this wave,", "AND wave was even?")
s += box(700, 604, 290, 82, "BONUS ENEMY", ["gold tint, 50 pts, spawns behind the row,", "isBonus = true - moves entirely on its own", "once it appears, not with the formation group"])
s += arrow_right(680, 698, 636) + label(710, 602, "Yes")
s += arrow_down(510, 682, 742) + label(495, 702, "No - normal enemy", anchor="end")
s += end(510, 756)
s += foot(W, H, [
    "GDD: Core Gameplay, World & Characters (Drift lore tie-ins for each stretch feature). Test Plan: Sections 5, 6, 7.",
])
save("diagram_activity_wave_spawn", s, width=1100)

# ---- A3: Shooting & Collision ----------------------------------------------
W, H = 1040, 1000
s = head(W, H, "Activity - Shooting & Collision Resolution", "Player.cs fires; Bullet.cs and Shield.cs both resolve hits the same guarded way")
s += start(520, 94) + arrow_down(520, 106, 132)
s += diamond(520, 134, 420, 96, "Space held, cooldown done,", "gameActive, not startFrame?")
s += self_loop(520, 134, 420, 96, "No - keep waiting / reloading")
s += arrow_down(520, 230, 258) + label(540, 248, "Yes", anchor="start")
s += box(250, 260, 540, 76, "Bullet FIRED", ["Instantiate(bulletPrefab), play shoot sound", "brief yellow flash + scale-up for ~0.1s (Bullet.Start())"])
s += arrow_down(520, 336, 364)
s += box(250, 366, 540, 50, "Bullet travels upward each frame", [])
s += arrow_down(520, 416, 444)
s += diamond(520, 446, 460, 108, "touches an Enemy or a Shield,", "AND other.enabled == true?")
s += self_loop(520, 446, 460, 108, "No contact yet - keep traveling")
s += arrow_right(750, 818, 500) + label(775, 460, "No - off top")
s += box(820, 472, 195, 56, "Bullet destroyed", ["(missed)"])
s += arrow_down(520, 554, 584) + label(540, 572, "Yes - touches it", anchor="start")
s += box(190, 586, 660, 108, "HIT RESOLUTION (Bullet.cs OR Shield.cs - same pattern)", ["other.enabled = false   <- stops a SECOND collider (Bullet or Shield)", "   from also registering this same enemy this same instant", "Enemy + Explosion/hit-effect shown, hit/damage sound plays", "GameManager.RegisterKill(pointValue)  [Shield: RegisterKill(0)]"])
s += arrow_down(520, 694, 724)
s += end(520, 738)
s += foot(W, H, [
    "The other.enabled guard is this session's double-kill-race fix: without it, a Bullet and a Shield reaching the",
    "same enemy in the same instant could both register a kill, ending a wave early with an enemy still visible.",
    "GDD: Core Gameplay. Test Plan: Sections 2 and 8.",
])
save("diagram_activity_shoot_collide", s, width=1100)

# ---- A4: Enemy Removal & Wave Progress -------------------------------------
W, H = 1000, 900
s = head(W, H, "Activity - An Enemy Leaves the Screen - Is the Wave Over? Is the Game?", "GameManager.RegisterKill() / RegisterEscape() / WaveCleared()")
s += start(500, 94) + arrow_down(500, 106, 132)
s += box(170, 134, 660, 70, "AN ENEMY IS GONE - one of three ways", ["shot by a Bullet, reached the bottom (escaped), or hit a Shield"])
s += arrow_down(500, 204, 232)
s += box(230, 234, 540, 56, "enemiesRemaining--", ["RegisterKill also adds points; RegisterEscape also costs a life"])
s += arrow_down(500, 290, 318)
s += diamond(500, 320, 320, 92, "enemiesRemaining", "<= 0 ?")
s += box(690, 336, 260, 56, "WAVE CONTINUES", [])
s += arrow_right(660, 688, 364) + label(710, 326, "No")
s += arrow_down(500, 412, 442) + label(515, 432, "Yes - wave cleared", anchor="start")
s += diamond(500, 444, 320, 92, "wave ==", "totalWaves ?")
s += box(710, 440, 250, 100, "NEXT WAVE", ["wave++", "SpawnEnemies() -", "see Wave Spawn", "diagram"])
s += arrow_right(660, 710, 490) + label(685, 428, "No")
s += arrow_down(500, 536, 566) + label(515, 556, "Yes - that was the last wave", anchor="start")
s += box(220, 568, 560, 84, "WIN", ["hasWon = true, gameActive = false", "\"You Win! Press R to Restart\" fades in over 0.5s"])
s += arrow_down(500, 652, 682)
s += end(500, 696)
s += f'<path d="M940,490 L940,696 L534,696" fill="none" stroke="{NAVY}" stroke-width="4"/><path d="M0,0 L-10,-4 L-10,4 Z" fill="{NAVY}" transform="translate(524,696) rotate(180)"/>\n'
s += label(735, 686, "play continues - the next wave's enemies are already on screen")
s += foot(W, H, [
    "Losing all 3 lives (tracked separately from enemiesRemaining) takes the same OnGUI fade-in path to",
    "\"Game Over\" instead of \"You Win\" - see GameManager.OnGUI(). GDD: Core Gameplay. Test Plan: Section 3.",
])
save("diagram_activity_wave_progress", s, width=1100)

# ---- A5: Power-Up Lifecycle -------------------------------------------------
W, H = 820, 900
s = head(W, H, "Activity - Power-Up Lifecycle", "PowerUpSpawner.cs, PowerUp.cs, Player.ActivateRapidFire()")
s += start(410, 94) + arrow_down(410, 106, 132)
s += box(130, 134, 560, 56, "PowerUpSpawner waits", ["Random.Range(minInterval, maxInterval) seconds"])
s += arrow_down(410, 190, 218)
s += box(150, 220, 520, 56, "Instantiate(powerUpPrefab)", ["falls at fallSpeed toward the bottom of the screen"])
s += arrow_down(410, 276, 304)
s += diamond(410, 306, 340, 96, "reaches the Player", "before falling off-screen?")
s += box(610, 324, 195, 60, "Falls off screen", ["destroyed, nothing happens"])
s += arrow_right(580, 610, 354) + label(595, 316, "No")
s += arrow_down(410, 402, 430) + label(430, 420, "Yes")
s += box(150, 432, 520, 70, "COLLECTED", ["PowerUp destroyed on contact", "player.ActivateRapidFire(5f) called"])
s += arrow_down(410, 502, 530)
s += box(150, 532, 520, 72, "RAPID FIRE ACTIVE (5 seconds)", ["Player.fireCooldownMax temporarily 0.05", "(from its normal 0.2)"])
s += arrow_down(410, 604, 632)
s += box(150, 634, 520, 56, "Timer expires", ["fireCooldownMax restored automatically"])
s += arrow_down(410, 690, 718)
s += end(410, 732)
s += foot(W, H, [
    "GDD: Core Gameplay, World & Characters (\"salvaged signal-boost tech\"). Test Plan: Section 9.",
])
save("diagram_activity_powerup", s, width=900)

# ---- A6: Restart -------------------------------------------------------------
W, H = 820, 760
s = head(W, H, "Activity - Restart", "GameManager.ResetGame() - the R key, only live once the game has ended")
s += start(410, 94) + arrow_down(410, 106, 132)
s += diamond(410, 134, 300, 92, "hasWon or hasLost,", "AND R key pressed?")
s += self_loop(410, 134, 300, 92, "No - R does nothing yet")
s += arrow_down(410, 226, 254) + label(430, 244, "Yes", anchor="start")
s += box(110, 256, 600, 140, "ResetGame()", ["score = 0, lives = 3, wave = 1, titleStartTime reset", "hasWon = hasLost = false, winLoseStartTime = -1", "every Shield in the scene -> ResetShield() (hits, color, reactivated)", "formationController.ResetFormation() (march speed back to its start)", "EnemySpawner.ClearEnemies() then SpawnEnemies() - Wave 1"])
s += arrow_down(410, 396, 426)
s += box(190, 428, 440, 56, "Fresh Wave 1 on screen", ["same as the original game start"])
s += arrow_down(410, 484, 514)
s += end(410, 528)
s += foot(W, H, [
    "GDD: Core Gameplay. Test Plan: Section 4 (also exercised again by every section that restarts between runs).",
])
save("diagram_activity_restart", s, width=900)

# ============================================================================
# STATE DIAGRAMS
# ============================================================================
def stateBox(x, y, w, h, title, lines=None):
    s = f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="16" fill="{NAVY}" stroke="{EDGE}" stroke-width="2.5"/>\n'
    ty = y + h/2 - (6 if lines else -4)
    s += f'<text x="{x+w/2}" y="{ty}" text-anchor="middle" font-family="Arial" font-size="13" font-weight="bold" fill="#f4f0e6">{esc(title)}</text>\n'
    if lines:
        ty += 16
        for l in lines:
            s += f'<text x="{x+w/2}" y="{ty}" text-anchor="middle" font-family="Consolas, monospace" font-size="10" fill="{LIGHT}">{esc(l)}</text>\n'; ty += 14
    return s, (x, y, w, h)

# ---- S1: Overall Game State --------------------------------------------------
W, H = 1180, 560
s = head(W, H, "State - Overall Game (GameManager)", "The state every other diagram in this document ultimately feeds into or out of")
rects = {}
b, r = stateBox(40, 230, 190, 80, "Title", ["gameActive = false"]); s += b; rects["title"] = r
b, r = stateBox(320, 230, 210, 80, "Playing", ["gameActive = true"]); s += b; rects["play"] = r
b, r = stateBox(620, 110, 220, 80, "Won", ["hasWon = true", "fading in"]); s += b; rects["won"] = r
b, r = stateBox(620, 350, 220, 80, "Lost", ["hasLost = true", "fading in"]); s += b; rects["lost"] = r
b, r = stateBox(940, 230, 200, 80, "Restarting", ["ResetGame()"]); s += b; rects["restart"] = r
s += conn(rects["title"], rects["play"], "Space pressed", bend=-20, label_off=(0, -55))
s += conn(rects["play"], rects["won"], "enemiesRemaining<=0, wave==totalWaves", bend=(-95, -75), label_off=(-55, -33))
s += conn(rects["play"], rects["lost"], "lives<=0", bend=10, label_off=(45, -8))
s += conn(rects["won"], rects["restart"], "R pressed", bend=-20, label_off=(25, -15))
s += conn(rects["lost"], rects["restart"], "R pressed", bend=20, label_off=(25, 15))
s += conn(rects["restart"], rects["play"], "SpawnEnemies()\nWave 1", bend=(0, -25), label_off=(0, -25))
s += foot(W, H, [
    "GDD: Core Gameplay. Test Plan: Sections 1, 3, 4, 10 all exercise a transition on this diagram.",
])
save("diagram_state_game", s, width=1250)

# ---- S2: Shield State ---------------------------------------------------------
W, H = 1180, 560
s = head(W, H, "State - A Single Shield (Shield.cs)", "hitsRemaining counts down; ResetGame() restores every Shield to Intact")
rects = {}
b, r = stateBox(40, 200, 230, 90, "Intact", ["hitsRemaining = starting value", "original color"]); s += b; rects["intact"] = r
b, r = stateBox(360, 200, 230, 90, "Damaged", ["hitsRemaining decreasing", "damageColors[...] shown"]); s += b; rects["dmg"] = r
b, r = stateBox(680, 200, 230, 90, "Destroyed", ["hitsRemaining <= 0", "SetActive(false)"]); s += b; rects["dead"] = r
s += conn(rects["intact"], rects["dmg"], "enemy hits it", label_off=(0, -60))
s += self_loop_box(rects["dmg"], "another hit (color advances)")
s += conn(rects["dmg"], rects["dead"], "hitsRemaining reaches 0", label_off=(0, -60))
# Big downward bend so this curve clears the BOTTOM of the Damaged box in
# between, rather than passing directly under it with little to no margin.
s += conn(rects["dead"], rects["intact"], "ResetGame() -> ResetShield()", bend=(0, 220), label_off=(0, 35))
s += foot(W, H, [
    "GDD: World & Characters (\"Kestrel's point-defense\"). Test Plan: Sections 4 and 8.",
])
save("diagram_state_shield", s, width=1250)

# ---- S3: Player Fire-Rate State ------------------------------------------------
W, H = 1000, 360
s = head(W, H, "State - Player Fire Rate", "Player.fireCooldownMax, driven by PowerUp.cs")
rects = {}
b, r = stateBox(60, 170, 280, 90, "Normal", ["fireCooldownMax = 0.2"]); s += b; rects["norm"] = r
b, r = stateBox(660, 170, 280, 90, "Rapid Fire", ["fireCooldownMax = 0.05", "for 5 seconds"]); s += b; rects["rapid"] = r
s += conn(rects["norm"], rects["rapid"], "power-up collected - ActivateRapidFire(5f)", bend=(0, -60), label_off=(0, -20))
s += conn(rects["rapid"], rects["norm"], "5 seconds elapse (coroutine restores it)", bend=(0, 60), label_off=(0, 20))
s += foot(W, H, [
    "GDD: World & Characters (\"salvaged signal-boost tech\"). Test Plan: Section 9.",
])
save("diagram_state_firerate", s, width=950)

# ---- S4: Formation Movement State ----------------------------------------------
W, H = 1200, 420
s = head(W, H, "State - Formation Movement (FormationController)", "Only active on even-numbered waves (formationModeActive)")
rects = {}
b, r = stateBox(60, 150, 260, 100, "Marching Right", ["direction = +1"]); s += b; rects["right"] = r
b, r = stateBox(470, 150, 260, 100, "Step Down", ["Translate(down * stepDown),", "moveSpeed *= speedRampPerEdge,", "then reverse direction"]); s += b; rects["step"] = r
b, r = stateBox(880, 150, 260, 100, "Marching Left", ["direction = -1"]); s += b; rects["left"] = r
s += conn(rects["right"], rects["step"], "nextX > xBoundary", label_off=(0, -18))
s += conn(rects["step"], rects["left"], "direction reversed", label_off=(0, -18))
s += conn(rects["left"], rects["step"], "nextX < -xBoundary", bend=60, label_off=(0, 18))
s += conn(rects["step"], rects["right"], "direction reversed", bend=-60, label_off=(0, -18))
s += foot(W, H, [
    "GDD: World & Characters (\"Kestrel Watch\" formation enemies). Test Plan: Section 7.",
])
save("diagram_state_formation", s, width=1260)

print("done")
