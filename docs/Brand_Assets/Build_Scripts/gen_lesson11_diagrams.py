import cairosvg
NAVY="#16305c"; EDGE="#0f2c52"
def arrow_down(x,y1,y2):
    return f'<path d="M{x},{y1} L{x},{y2-2}" stroke="{NAVY}" stroke-width="4"/><path d="M0,0 L-10,-4 L-10,4 Z" fill="{NAVY}" transform="translate({x},{y2}) rotate(90)"/>\n'
def arrow_right(x1,x2,y):
    return f'<path d="M{x1},{y} L{x2-8},{y}" fill="none" stroke="{NAVY}" stroke-width="4"/><path d="M0,0 L-10,-4 L-10,4 Z" fill="{NAVY}" transform="translate({x2},{y}) rotate(0)"/>\n'
def box(x,y,w,h,title,lines,sub=None):
    s=f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="10" fill="{NAVY}" stroke="{EDGE}" stroke-width="2.5"/>\n'
    s+=f'<text x="{x+w/2}" y="{y+22}" text-anchor="middle" font-family="Arial" font-size="14" font-weight="bold" fill="#f4f0e6">{title}</text>\n'
    yy=y+40
    for l in lines:
        s+=f'<text x="{x+w/2}" y="{yy}" text-anchor="middle" font-family="Consolas, monospace" font-size="11.5" fill="#cfe0f4">{l}</text>\n'; yy+=18
    if sub:
        s+=f'<text x="{x+w/2}" y="{yy}" text-anchor="middle" font-family="Arial" font-size="10.5" fill="#cfe0f4" font-style="italic">{sub}</text>\n'
    return s
def diamond(cx,y,w,h,l1,l2=None):
    s=f'<polygon points="{cx},{y} {cx+w/2},{y+h/2} {cx},{y+h} {cx-w/2},{y+h/2}" fill="#e8c25a" stroke="#a97e1f" stroke-width="2.5"/>\n'
    if l2:
        s+=f'<text x="{cx}" y="{y+h/2-2}" text-anchor="middle" font-family="Arial" font-size="13" font-weight="bold" fill="#3a2d0a">{l1}</text>\n'
        s+=f'<text x="{cx}" y="{y+h/2+15}" text-anchor="middle" font-family="Consolas, monospace" font-size="12" fill="#3a2d0a">{l2}</text>\n'
    else:
        s+=f'<text x="{cx}" y="{y+h/2+4}" text-anchor="middle" font-family="Arial" font-size="13" font-weight="bold" fill="#3a2d0a">{l1}</text>\n'
    return s
def label(x,y,t,anchor="middle"):
    return f'<text x="{x}" y="{y}" text-anchor="{anchor}" font-family="Arial" font-size="12" fill="#555555" font-style="italic">{t}</text>\n'
def start(cx,cy): return f'<circle cx="{cx}" cy="{cy}" r="12" fill="{NAVY}"/>\n'
def end(cx,cy): return f'<circle cx="{cx}" cy="{cy}" r="14" fill="#ffffff" stroke="{NAVY}" stroke-width="3"/><circle cx="{cx}" cy="{cy}" r="7" fill="{NAVY}"/>\n'
def head(W,H,title,sub):
    return (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {W} {H}" width="{W}" height="{H}">\n<rect width="{W}" height="{H}" fill="#ffffff"/>\n'
     f'<text x="{W/2}" y="42" text-anchor="middle" font-family="Georgia, \'Times New Roman\', serif" font-size="22" font-weight="bold" fill="#1c4a86">{title}</text>\n'
     f'<text x="{W/2}" y="66" text-anchor="middle" font-family="Arial" font-size="14" fill="#888888" font-style="italic">{sub}</text>\n')
def foot(W,H,lines):
    s=""; y=H-80
    for l in lines:
        s+=f'<text x="{W/2}" y="{y}" text-anchor="middle" font-family="Arial" font-size="15" fill="#555555" font-style="italic">{l}</text>\n'; y+=22
    s+=f'<text x="{W/2}" y="{H-24}" text-anchor="middle" font-family="Georgia, \'Times New Roman\', serif" font-size="13" fill="#a97e1f" font-style="italic">VIDEO GAME CREATION</text></svg>'
    return s
def save(name,svg):
    open(name+".svg","w").write(svg); cairosvg.svg2png(bytestring=svg.encode(),write_to=name+".png",output_width=1000)

# ---------- Activity diagram: wave flow
W,H=1000,800
s=head(W,H,"One Enemy Down - Is the Wave Over? Is the Game?","The same shape in every engine, whatever the exact code or blocks look like")
s+=start(500,96)+arrow_down(500,108,134)
s+=box(240,138,520,56,"AN ENEMY IS DESTROYED",["enemies_remaining goes down by 1, score goes up by 10"])
s+=arrow_down(500,194,222)
s+=diamond(500,224,340,100,"enemies_remaining","&lt;= 0 ?")
s+=arrow_right(670,730,274)+label(700,262,"No")
s+=box(735,246,230,56,"WAVE CONTINUES",["keep playing"])
s+=arrow_down(500,324,356)+label(520,346,"Yes - the wave is cleared","start")
s+=diamond(500,358,340,100,"wave","== total_waves ?")
s+=arrow_right(670,730,408)+label(700,396,"No")
s+=box(735,368,230,118,"NEXT WAVE",["wave = wave + 1","enemies_remaining = 5","spawn_enemies"],"score, lives, game_active untouched")
s+=arrow_down(500,458,490)+label(520,480,"Yes - that was the last wave","start")
s+=box(250,492,500,84,"THE REAL WIN",["game_active = false","show the win message - then R restarts"])
s+=arrow_down(500,576,608)
s+=end(500,628)
s+=f'<path d="M850,486 L850,628 L534,628" fill="none" stroke="{NAVY}" stroke-width="4"/><path d="M0,0 L-10,-4 L-10,4 Z" fill="{NAVY}" transform="translate(524,628) rotate(180)"/>\n'
s+=label(690,618,"play continues - a fresh set of enemies is at the top")
s+=foot(W,H,["spawn_enemies is the ONE routine that creates a wave: launch, restart and every","new wave all call it. The enemy-creating code still exists only once."])
save("diagram_activity_wave_flow",s)

# ---------- GML Visual L11 Level 1
W=1000
parts=[]; y=100
def sec(t):
    global y
    parts.append(f'<text x="500" y="{y}" text-anchor="middle" font-family="Arial" font-size="13" fill="#a97e1f" font-style="italic" font-weight="bold">{t}</text>\n'); y+=14
def blk(title,lines,sub=None,x=180,w=640,connect=True):
    global y
    h=40+18*len(lines)+(18 if sub else 0)+4
    if connect and parts and parts[-1].startswith('<path'): pass
    parts.append(box(x,y,w,h,title,lines,sub)); y+=h
def link(): 
    global y
    parts.append(arrow_down(500,y,y+24)); y+=24
def endn():
    global y
    parts.append(arrow_down(500,y,y+24)); y+=24; parts.append(end(500,y+14)); y+=70
sec("scr_spawn_enemies (NEW script resource) - top block: DECLARE A NEW FUNCTION, Name = spawn_enemies")
blk("YOUR EXISTING SPAWN LOOP BLOCKS (moved here from start_game)",["Repeat 5: Create Instance of obj_enemy","at X: 80 + enemy_count * 96   Y: 80"]); endn()
sec("scr_start_game - inside DECLARE A NEW FUNCTION start_game, after the existing Set blocks (the spawn loop is gone)")
blk("SET VARIABLE   (new)",["Target: obj_gamemanager  |  wave = 1"]); link()
blk("FUNCTION CALL   (replaces the spawn loop)",["Function: spawn_enemies"],"leave Target empty, Temp unchecked"); endn()
sec("obj_gamemanager's Create event, then its Draw GUI event")
blk("SET VARIABLE (x2)   (new, in Create)",["wave = 1   |   total_waves = 3"]); link()
blk("DRAW VALUE   (new, in Draw GUI, near Score and Lives)",["Caption: Wave:  |  Value: wave  |  X: 20  |  Y: 80"]); endn()
sec("obj_bullet's Collision event with obj_enemy - the existing win check grows a second question")
blk("IF VARIABLE   (existing)",["Target: obj_gamemanager   enemies_remaining  &lt;=  0"]); link()
blk("IF VARIABLE   (new, nested INSIDE the one above)",["Target: obj_gamemanager   wave  &gt;=  obj_gamemanager.total_waves"],"True: your existing win blocks (Set Variable has_won = true, Set Variable game_active = false)"); link()
blk("ELSE   (new, directly after the nested If Variable)",["SET VARIABLE:  Target obj_gamemanager,  wave,  Value 1,  Relative checked (adds 1)","SET VARIABLE:  Target obj_gamemanager,  enemies_remaining = 5","FUNCTION CALL:  Function = spawn_enemies"]); endn()
H=y+100
svg=head(W,H,"GML Visual: Level 1 Waves","scr_spawn_enemies, scr_start_game, obj_gamemanager and obj_bullet - the block-for-block equivalent of the Level 1 code")
svg+="".join(parts)
svg+=foot(W,H,["spawn_enemies is written once and called from three places:","start_game, and the else branch of the win check."]).replace('</svg>','</svg>')
save("diagram_gml_visual_l11_level1",svg)
print(H)
