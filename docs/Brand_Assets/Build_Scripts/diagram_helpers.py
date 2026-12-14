"""
Shared SVG diagram-drawing primitives, factored out of gen_unity_tdd_diagrams.py
so the Godot and GameMaker TDD diagram generators can reuse the exact same
visual language (box/diamond/arrow shapes, navy/gold palette, B&W variant)
without copy-pasting hundreds of lines of generic drawing code per engine.
None of this file is engine-specific - only the generator scripts that import
it (gen_godot_tdd_diagrams.py, gen_gamemaker_tdd_diagrams.py) contain the
actual class/activity/state CONTENT for each engine's port.
"""
import cairosvg, math, html as _html, sys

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

def self_loop(cx, y, w, h, text):
    vx, vy = cx - w / 2, y + h / 2
    y_top, y_bot = vy - 18, vy + 18
    cp2x, cp2y = vx - 85, y_bot + 28
    s = (f'<path d="M{vx},{y_top} C{vx-85},{y_top-28} {cp2x},{cp2y} {vx},{y_bot}" '
         f'fill="none" stroke="{NAVY}" stroke-width="3"/>\n')
    tang = math.degrees(math.atan2(y_bot - cp2y, vx - cp2x))
    s += f'<path d="M0,0 L-13,-5 L-10,5 Z" fill="{NAVY}" transform="translate({vx},{y_bot}) rotate({tang})"/>\n'
    s += label(vx - 100, vy + 5, text, anchor="end")
    return s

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
    mx, my = (acx + bcx) / 2 + bx_, (acy + bcy) / 2 + by_
    x1, y1 = rect_edge(ax, ay, aw, ah, mx, my)
    x2, y2 = rect_edge(bx, by, bw, bh, mx, my)
    dash = ' stroke-dasharray="7,5"' if dashed else ''
    s = f'<path d="M{x1},{y1} Q{mx},{my} {x2},{y2}" fill="none" stroke="{color}" stroke-width="2.5"{dash}/>\n'
    tang = math.degrees(math.atan2(y2 - my, x2 - mx))
    s += f'<path d="M0,0 L-11,-5 L-11,5 Z" fill="{color}" transform="translate({x2},{y2}) rotate({tang})"/>\n'
    if text:
        text = text.replace("\n", " ")
        tx = 0.25 * x1 + 0.5 * mx + 0.25 * x2 + label_off[0]
        ty = 0.25 * y1 + 0.5 * my + 0.25 * y2 + label_off[1]
        w = 6.3 * len(text) + 10
        s += f'<rect x="{tx-w/2}" y="{ty-9}" width="{w}" height="15" fill="#ffffff" opacity="0.88"/>\n'
        s += f'<text x="{tx}" y="{ty+3}" text-anchor="middle" font-family="Arial" font-size="10.5" fill="#333333">{esc(text)}</text>\n'
    return s

def class_box_w(title, fields, methods, min_w=250):
    charW = 8.0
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

def stateBox(x, y, w, h, title, lines=None):
    s = f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="16" fill="{NAVY}" stroke="{EDGE}" stroke-width="2.5"/>\n'
    ty = y + h/2 - (6 if lines else -4)
    s += f'<text x="{x+w/2}" y="{ty}" text-anchor="middle" font-family="Arial" font-size="13" font-weight="bold" fill="#f4f0e6">{esc(title)}</text>\n'
    if lines:
        ty += 16
        for l in lines:
            s += f'<text x="{x+w/2}" y="{ty}" text-anchor="middle" font-family="Consolas, monospace" font-size="10" fill="{LIGHT}">{esc(l)}</text>\n'; ty += 14
    return s, (x, y, w, h)

class RowLayout:
    """Re-creates the Unity generator's row()/cursor_y/rects pattern as a
    small stateful helper, so each engine's Class Diagram script can lay out
    its own (possibly different number of) classes without re-deriving the
    centering/spacing math."""
    def __init__(self, W, margin=60, col_gap=85, row_gap=75, top=96):
        self.W = W; self.MARGIN = margin; self.COL_GAP = col_gap; self.ROW_GAP = row_gap
        self.cursor_y = top
        self.s_body = ""
        self.rects = {}

    def row(self, items):
        y = self.cursor_y
        widths = [class_box_w(title, fields, methods) for (_, title, fields, methods) in items]
        total_w = sum(widths) + self.COL_GAP * (len(items) - 1)
        x = self.MARGIN + max(0, (self.W - 2 * self.MARGIN - total_w) / 2)
        max_h = 0
        for (name, title, fields, methods), w in zip(items, widths):
            svg, rect = classBox(x, y, title, fields, methods)
            self.rects[name] = rect
            self.s_body += svg
            max_h = max(max_h, rect[3])
            x += w + self.COL_GAP
        self.cursor_y = y + max_h + self.ROW_GAP
