"""
Godot (GDScript) TDD diagrams - full parity with Unity's diagram set (one
Class Diagram, six Activity diagrams, four State diagrams), every box and
label using the Godot Complete Codebase's actual script/field/method names.
Reuses the exact navy/gold visual language from the Unity diagrams via
diagram_helpers.py. A Godot student should never need to open the Unity TDD
to understand their own engine's diagrams - this package is self-contained.
Run with --bw for the printable black-and-white variant.
"""
from diagram_helpers import *

# ============================================================================
# CLASS DIAGRAM
# ============================================================================
rl = RowLayout(W := 2000)

rl.row([("GM", "GameManager  (class_name)",
    ["+static int    enemies_remaining = 5", "+static bool   has_won = false", "+static bool   has_lost = false",
     "+static bool   game_active = false", "+static bool   game_started = false", "+static int    lives = 3",
     "+static int    score = 0", "+static int    wave = 1", "+static int    total_waves = 3",
     "+static bool   next_wave_requested = false", "+static float  wave_message_time_left = 0.0",
     "+static int    start_frame = -1", "+static float  win_lose_start_time = -1.0",
     "+static float  title_start_time = -1.0", "+static GameManager instance",
     "+EnemySpawner  spawner", "+FormationController formation_controller",
     "+Label         banner_label", "+AudioStreamPlayer sfx_player", "+AudioStream   life_lost_sound .. wave_clip"],
    ["_ready()", "_process(delta)", "+static register_kill(points=10)",
     "+static register_escape()", "-static _wave_cleared()", "+reset_game()", "-_update_banner()"])])

rl.row([
    ("ES", "EnemySpawner  (class_name)", ["-PackedScene enemy_scene", "-float bonus_spawn_delay = 0.75", "-Timer bonus_timer"],
        ["+clear_enemies()", "+spawn_enemies()", "-_on_bonus_timer_timeout()"]),
    ("HUD", "HUD", ["+Label score_label", "+Label lives_label", "+Label wave_label"], ["_process(delta)"]),
    ("PL", "Player  (class_name)",
        ["-PackedScene bullet_scene", "-float fire_cooldown_max = 0.2", "-float bullet_y_offset = 0.7",
         "-AudioStreamPlayer fire_audio", "-Texture2D sprite_default .. sprite_down", "-AudioStreamPlayer walking_beep",
         "-float x_boundary = 8.0", "-float y_boundary = 4.5"],
        ["_process(delta)", "-_handle_movement(delta)", "-_handle_firing(delta)", "+activate_rapid_fire(duration)"]),
])

rl.row([
    ("SH", "Shield  (class_name)",
        ["+int hits_remaining = 3", "+Array[Color] damage_colors", "-int _starting_hits", "-Color _starting_color"],
        ["_ready()", "-_on_area_entered(other)", "+reset_shield()"]),
    ("EN", "Enemy  (class_name)",
        ["+float speed = 1.5", "+int point_value = 10", "+bool is_bonus = false", "+int bonus_direction = 1",
         "+bool is_being_destroyed = false", "+PackedScene explosion_scene", "+Texture2D flash_texture"],
        ["_ready()", "_process(delta)", "+handle_hit()  (async/await)"]),
    ("BU", "Bullet  (class_name)",
        ["+float speed = 6.0", "+AudioStream hit_sound", "-float _flash_timer"],
        ["_ready()", "_process(delta)", "-_on_area_entered(other)"]),
])

rl.row([
    ("EX", "Explosion", [], ["_ready()", "_process(delta)"]),
    ("PUS", "PowerUpSpawner", ["-PackedScene power_up_scene", "-float min_interval = 8.0", "-float max_interval = 15.0"],
        ["_ready()", "_process(delta)"]),
    ("PU", "PowerUp", ["+float fall_speed = 1.0"], ["_process(delta)", "-_on_area_entered(other)"]),
])

rl.row([
    ("FC", "FormationController  (class_name)",
        ["+static formation_mode_active()", "-float move_speed = 4.5", "-float max_move_speed = 7.0",
         "-float speed_ramp_per_edge = 1.2", "-float bonus_speed_multiplier = 1.8",
         "-float step_down = 0.5", "-float x_boundary = 8.0", "-int _direction = 1", "-float _starting_move_speed"],
        ["_ready()", "_process(delta)", "+reset_formation()"]),
])

rects = rl.rects
H = rl.cursor_y + 110
s = head(W, H, "Kestrel Watch (Godot Port) - Class Diagram", "Every script, with its exported/typed fields and methods - the Godot equivalent of Unity's 12-script picture")
s += rl.s_body
s += aggregation(rects["GM"], rects["ES"], "spawner", label_off=(-55, -8))
s += conn(rects["ES"], rects["EN"], "«instantiate»", dashed=True, bend=(0, 20))
s += conn(rects["EN"], rects["EX"], "«instantiate»", dashed=True)
s += conn(rects["PL"], rects["BU"], "«instantiate»", dashed=True, bend=(55, 0))
s += conn(rects["PUS"], rects["PU"], "«instantiate»", dashed=True, bend=(-20, 24))
s += foot(W, H, [
    "Open diamond = aggregation (holds a typed @export reference). Dashed arrow = dependency - «instantiate» (PackedScene.instantiate() at runtime).",
    "GameManager also aggregates FormationController (field: formation_controller) - not drawn as a line above, same reasoning as the Unity diagram.",
    "Structural note: Player.cs + PlayerMovement.cs (Unity, two components) merge into one Player class here - Godot allows only one script per node.",
])
save("diagram_godot_class_kestrelwatch", s, width=2200)

# ============================================================================
# ACTIVITY DIAGRAMS
# ============================================================================

# ---- A1: Title & Start -----------------------------------------------------
W, H = 900, 760
s = head(W, H, "Activity (Godot) - Title Screen & Start", "GameManager._update_banner() / _process(), Player._handle_firing()'s guard")
s += start(450, 94) + arrow_down(450, 106, 132)
s += box(190, 134, 520, 60, "TITLE SCREEN SHOWING", ["GameManager._update_banner(): \"Kestrel Watch\"", "\"Press SPACE to begin your watch\" - centered, fades in over 0.5s"])
s += arrow_down(450, 194, 224)
s += diamond(450, 226, 320, 92, "ui_select (Space) pressed", "this frame?")
s += self_loop(450, 226, 320, 92, "No - keep waiting")
s += arrow_down(450, 318, 350) + label(470, 338, "Yes", anchor="start")
s += box(170, 352, 560, 118, "START THE RUN", ["game_active = true", "start_frame = Engine.get_process_frames()  (Player checks this so the", "  very press that starts the game can't also fire a bullet)", "play Game Start Sound"])
s += arrow_down(450, 470, 500)
s += box(190, 502, 520, 56, "EnemySpawner.spawn_enemies() - Wave 1", ["5 enemies placed - see the Wave Spawn activity diagram"])
s += arrow_down(450, 558, 588)
s += end(450, 602)
s += foot(W, H, [
    "GDD: Core Gameplay (\"title screen\" stretch feature). Test Plan: Section 1.",
])
save("diagram_godot_activity_title_start", s, width=1000)

# ---- A2: Wave Spawn ---------------------------------------------------------
W, H = 1020, 900
s = head(W, H, "Activity (Godot) - Spawning a Wave", "EnemySpawner.spawn_enemies() - called at game start and after every wave clears")
s += start(510, 94) + arrow_down(510, 106, 132)
s += box(230, 134, 560, 56, "spawn_enemies() CALLED", ["enemies_remaining = 4 + wave   (count grows each wave)"])
s += arrow_down(510, 190, 218)
s += diamond(510, 220, 300, 90, "wave % 2 == 0", "(even wave)?")
s += box(690, 234, 300, 76, "FORMATION MODE", ["FormationController.formation_mode_active()", "= true - enemies march together"])
s += arrow_right(670, 688, 262) + label(700, 224, "Yes")
s += arrow_down(510, 310, 338) + label(460, 330, "No")
s += box(210, 340, 600, 60, "LANE MODE (the default)", ["each enemy descends independently down its own lane"])
s += arrow_down(510, 400, 430)
s += box(160, 432, 700, 122, "PER-ENEMY SETUP (every enemy, either mode)", ["color striped red/pink by spawn order (enemy_index % 2)", "point_value = randi_range(5, 15)", "speed *= randf_range(0.75, 1.3) - APPLIED BY THE SPAWNER, not Enemy._ready() -", "  Godot's instantiate() runs _ready() before the spawner can set speed; see note below"])
s += arrow_down(510, 554, 584)
s += diamond(510, 586, 340, 96, "last enemy in this wave,", "AND wave was even?")
s += box(700, 604, 290, 82, "BONUS ENEMY", ["gold tint, 50 pts, spawns behind the row", "via a one-shot Timer, is_bonus = true -", "moves entirely on its own once it appears"])
s += arrow_right(680, 698, 636) + label(710, 602, "Yes")
s += arrow_down(510, 682, 742) + label(495, 702, "No - normal enemy", anchor="end")
s += end(510, 756)
s += foot(W, H, [
    "The speed-variance ordering note is a genuine Godot-vs-Unity execution-order difference, not a stylistic choice - see EnemySpawner.gd's comments.",
    "GDD: Core Gameplay, World & Characters. Test Plan: Sections 5, 6, 7.",
])
save("diagram_godot_activity_wave_spawn", s, width=1100)

# ---- A3: Shooting & Collision -----------------------------------------------
W, H = 1040, 1000
s = head(W, H, "Activity (Godot) - Shooting & Collision Resolution", "Player._handle_firing() fires; Bullet and Shield both resolve hits the same guarded way")
s += start(520, 94) + arrow_down(520, 106, 132)
s += diamond(520, 134, 420, 96, "Space held, cooldown done,", "game_active, not start_frame?")
s += self_loop(520, 134, 420, 96, "No - keep waiting / reloading")
s += arrow_down(520, 230, 258) + label(540, 248, "Yes", anchor="start")
s += box(250, 260, 540, 76, "Bullet INSTANTIATED", ["bullet_scene.instantiate(), play shoot sound", "brief yellow flash + scale-up for ~0.1s (Bullet._ready())"])
s += arrow_down(520, 336, 364)
s += box(250, 366, 540, 50, "Bullet travels upward each frame (-Y)", [])
s += arrow_down(520, 416, 444)
s += diamond(520, 446, 460, 108, "area_entered fires on an Enemy,", "AND !enemy.is_being_destroyed?")
s += self_loop(520, 446, 460, 108, "No contact yet - keep traveling")
s += arrow_right(750, 818, 500) + label(775, 460, "No - off top")
s += box(820, 472, 195, 56, "Bullet queue_free()'d", ["(missed)"])
s += arrow_down(520, 554, 584) + label(540, 572, "Yes - touches it", anchor="start")
s += box(190, 586, 660, 108, "HIT RESOLUTION (Bullet OR Shield - same pattern)", ["enemy.is_being_destroyed = true   <- stops a SECOND collider (Bullet or Shield)", "   from also registering this same enemy this same instant", "Enemy + Explosion/hit-effect shown, hit/damage sound plays", "GameManager.register_kill(point_value)  [Shield: register_kill(0)]"])
s += arrow_down(520, 694, 724)
s += end(520, 738)
s += foot(W, H, [
    "is_being_destroyed is an explicit flag, not a monitoring/monitorable toggle - those take effect next physics step in Godot, not synchronously.",
    "GDD: Core Gameplay. Test Plan: Sections 2 and 8.",
])
save("diagram_godot_activity_shoot_collide", s, width=1100)

# ---- A4: Restart -------------------------------------------------------------
W, H = 820, 760
s = head(W, H, "Activity (Godot) - Restart", "GameManager.reset_game() - the R key, only live once the game has ended")
s += start(410, 94) + arrow_down(410, 106, 132)
s += diamond(410, 134, 300, 92, "has_won or has_lost,", "AND restart pressed?")
s += self_loop(410, 134, 300, 92, "No - R does nothing yet")
s += arrow_down(410, 226, 254) + label(430, 244, "Yes", anchor="start")
s += box(110, 256, 600, 140, "reset_game()", ["score = 0, lives = 3, wave = 1, title_start_time reset", "has_won = has_lost = false, win_lose_start_time = -1", "every Shield (found via get_tree().get_nodes_in_group) -> reset_shield()", "formation_controller.reset_formation() (march speed back to its start)", "EnemySpawner.clear_enemies() then spawn_enemies() - Wave 1"])
s += arrow_down(410, 396, 426)
s += box(190, 428, 440, 56, "Fresh Wave 1 on screen", ["same as the original game start"])
s += arrow_down(410, 484, 514)
s += end(410, 528)
s += foot(W, H, [
    "GDD: Core Gameplay. Test Plan: Section 4 (also exercised again by every section that restarts between runs).",
])
save("diagram_godot_activity_restart", s, width=900)

# ---- A5: Power-Up Lifecycle -------------------------------------------------
W, H = 820, 900
s = head(W, H, "Activity (Godot) - Power-Up Lifecycle", "PowerUpSpawner, PowerUp, Player.activate_rapid_fire()")
s += start(410, 94) + arrow_down(410, 106, 132)
s += box(130, 134, 560, 56, "PowerUpSpawner waits", ["randf_range(min_interval, max_interval) seconds"])
s += arrow_down(410, 190, 218)
s += box(150, 220, 520, 56, "power_up_scene.instantiate()", ["falls at fall_speed toward the bottom of the screen"])
s += arrow_down(410, 276, 304)
s += diamond(410, 306, 340, 96, "reaches the Player", "before falling off-screen?")
s += box(570, 318, 220, 72, "Falls off screen", ["queue_free()'d,", "nothing happens"])
s += arrow_right(580, 570, 354) + label(585, 316, "No")
s += arrow_down(410, 402, 430) + label(430, 420, "Yes")
s += box(150, 432, 520, 70, "COLLECTED", ["PowerUp queue_free()'d on contact", "player.activate_rapid_fire(5.0) called"])
s += arrow_down(410, 502, 530)
s += box(150, 532, 520, 72, "RAPID FIRE ACTIVE (5 seconds)", ["Player.fire_cooldown_max temporarily 0.05", "(from its normal 0.2)"])
s += arrow_down(410, 604, 632)
s += box(150, 634, 520, 56, "Timer expires (await get_tree().create_timer)", ["fire_cooldown_max restored automatically"])
s += arrow_down(410, 690, 718)
s += end(410, 732)
s += foot(W, H, [
    "GDD: Core Gameplay, World & Characters (\"salvaged signal-boost tech\"). Test Plan: Section 9.",
])
save("diagram_godot_activity_powerup", s, width=900)

# ============================================================================
# STATE DIAGRAMS
# ============================================================================

# ---- S1: Overall Game State --------------------------------------------------
W, H = 1180, 560
s = head(W, H, "State (Godot) - Overall Game (GameManager)", "The state every other diagram in this document ultimately feeds into or out of")
rects = {}
b, r = stateBox(40, 230, 190, 80, "Title", ["game_active = false"]); s += b; rects["title"] = r
b, r = stateBox(320, 230, 210, 80, "Playing", ["game_active = true"]); s += b; rects["play"] = r
b, r = stateBox(620, 110, 220, 80, "Won", ["has_won = true", "fading in"]); s += b; rects["won"] = r
b, r = stateBox(620, 350, 220, 80, "Lost", ["has_lost = true", "fading in"]); s += b; rects["lost"] = r
b, r = stateBox(940, 230, 200, 80, "Restarting", ["reset_game()"]); s += b; rects["restart"] = r
s += conn(rects["title"], rects["play"], "Space pressed", bend=-20, label_off=(0, -55))
s += conn(rects["play"], rects["won"], "enemies_remaining<=0, wave==total_waves", bend=(-95, -75), label_off=(-55, -33))
s += conn(rects["play"], rects["lost"], "lives<=0", bend=10, label_off=(45, -8))
s += conn(rects["won"], rects["restart"], "R pressed", bend=-20, label_off=(25, -15))
s += conn(rects["lost"], rects["restart"], "R pressed", bend=20, label_off=(25, 15))
s += conn(rects["restart"], rects["play"], "spawn_enemies()\nWave 1", bend=(0, -25), label_off=(0, -25))
s += foot(W, H, [
    "Identical shape to the Unity/GameMaker version - this state machine is the one thing every engine's port keeps byte-for-byte equivalent.",
    "GDD: Core Gameplay. Test Plan: Sections 1, 3, 4, 10.",
])
save("diagram_godot_state_game", s, width=1250)

# ---- S2: Formation Movement State ----------------------------------------------
W, H = 1200, 420
s = head(W, H, "State (Godot) - Formation Movement (FormationController)", "Only active on even-numbered waves (formation_mode_active())")
rects = {}
b, r = stateBox(60, 150, 260, 100, "Marching Right", ["_direction = +1"]); s += b; rects["right"] = r
b, r = stateBox(470, 150, 260, 100, "Step Down", ["position.y += step_down,", "move_speed = min(move_speed *", "  speed_ramp_per_edge, max_move_speed)"]); s += b; rects["step"] = r
b, r = stateBox(880, 150, 260, 100, "Marching Left", ["_direction = -1"]); s += b; rects["left"] = r
s += conn(rects["right"], rects["step"], "next_x > x_boundary", label_off=(0, -18))
s += conn(rects["step"], rects["left"], "direction reversed", label_off=(0, -18))
s += conn(rects["left"], rects["step"], "next_x < -x_boundary", bend=60, label_off=(0, 18))
s += conn(rects["step"], rects["right"], "direction reversed", bend=-60, label_off=(0, -18))
s += foot(W, H, [
    "The bonus enemy (is_bonus) runs a completely separate copy of this same state machine, with its own bonus_direction - see the Complete Codebase.",
    "GDD: World & Characters (\"Kestrel Watch\" formation enemies). Test Plan: Section 7.",
])
save("diagram_godot_state_formation", s, width=1260)

# ---- S3: Shield State ---------------------------------------------------------
W, H = 1180, 560
s = head(W, H, "State (Godot) - A Single Shield", "hits_remaining counts down; reset_game() restores every Shield to Intact")
rects = {}
b, r = stateBox(40, 200, 230, 90, "Intact", ["hits_remaining = starting value", "original color"]); s += b; rects["intact"] = r
b, r = stateBox(360, 200, 230, 90, "Damaged", ["hits_remaining decreasing", "damage_colors[...] shown"]); s += b; rects["dmg"] = r
b, r = stateBox(680, 200, 230, 90, "Destroyed", ["hits_remaining <= 0", "visible = false, monitoring = false"]); s += b; rects["dead"] = r
s += conn(rects["intact"], rects["dmg"], "enemy area_entered", label_off=(0, -60))
s += self_loop_box(rects["dmg"], "another hit (color advances)")
s += conn(rects["dmg"], rects["dead"], "hits_remaining reaches 0", label_off=(0, -60))
s += conn(rects["dead"], rects["intact"], "reset_game() -> reset_shield()", bend=(0, 220), label_off=(0, 35))
s += foot(W, H, [
    "visible/monitoring/monitorable are toggled, never queue_free() - so there's still a live node for reset_shield() to find and reactivate.",
    "GDD: World & Characters (\"Kestrel's point-defense\"). Test Plan: Sections 4 and 8.",
])
save("diagram_godot_state_shield", s, width=1250)

# ---- S4: Player Fire-Rate State ------------------------------------------------
W, H = 1000, 360
s = head(W, H, "State (Godot) - Player Fire Rate", "Player.fire_cooldown_max, driven by PowerUp")
rects = {}
b, r = stateBox(60, 170, 280, 90, "Normal", ["fire_cooldown_max = 0.2"]); s += b; rects["norm"] = r
b, r = stateBox(660, 170, 280, 90, "Rapid Fire", ["fire_cooldown_max = 0.05", "for 5 seconds"]); s += b; rects["rapid"] = r
s += conn(rects["norm"], rects["rapid"], "power-up collected - activate_rapid_fire(5.0)", bend=(0, -60), label_off=(0, -20))
s += conn(rects["rapid"], rects["norm"], "5 seconds elapse (await restores it)", bend=(0, 60), label_off=(0, 20))
s += foot(W, H, [
    "GDD: World & Characters (\"salvaged signal-boost tech\"). Test Plan: Section 9.",
])
save("diagram_godot_state_firerate", s, width=950)

print("done")
