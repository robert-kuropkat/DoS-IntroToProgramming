"""
GameMaker (GML) TDD diagrams - full parity with Unity's diagram set (one
Class Diagram, six Activity diagrams, four State diagrams), every box and
label using the GameMaker Complete Codebase's actual object/variable/event
names. Reuses diagram_helpers.py. A GameMaker student should never need to
open the Unity TDD to understand their own engine's diagrams - this package
is self-contained. Run with --bw for the printable black-and-white variant.
"""
from diagram_helpers import *

# ============================================================================
# CLASS DIAGRAM
# ============================================================================
# GameMaker has no Inspector-wired reference fields (objects reach each
# other via `with(obj_x)`) and no per-instance method "ownership" the way a
# class diagram's compartments usually imply - so each box here lists an
# object's instance variables (top) and its Events/Scripts (bottom) instead
# of fields/methods in the strict OOP sense. global.* state is called out on
# its own, since it isn't "owned" by any one object the way GameManager's
# static fields are in Unity/Godot.
rl = RowLayout(W := 2000)

rl.row([("GM", "obj_game_manager",
    ["(global.* state - see footer)", "win_lose_start_time", "title_start_time"],
    ["Create Event", "Begin Step Event", "Step Event", "Draw GUI Event"])])

rl.row([
    ("ES", "obj_enemy_spawner", ["bonus_spawn_delay = 0.75", "bonus_spawn_x / bonus_spawn_y"],
        ["Create Event", "scr_clear_enemies()", "scr_spawn_enemies()", "Alarm 0 Event"]),
    ("HUD", "obj_hud", [], ["Draw GUI Event"]),
    ("PL", "obj_player",
        ["fire_cooldown_max = 0.2", "fire_cooldown", "bullet_y_offset = 0.7", "move_speed = 3",
         "x_boundary = 8, y_boundary = 4.5", "blink_time", "rapid_fire_original"],
        ["Create Event", "Step Event  (MOVEMENT + FIRING)", "scr_activate_rapid_fire(duration)", "Alarm 0 Event"]),
])

rl.row([
    ("SH", "obj_shield",
        ["hits_remaining = 3", "damage_colors[]", "starting_hits / starting_blend", "broken = false"],
        ["Create Event", "Collision Event (obj_enemy)", "scr_reset_shield()"]),
    ("EN", "obj_enemy",
        ["speed_y = 1.5", "point_value = 10", "is_bonus = false", "bonus_direction = 1",
         "being_destroyed = false", "normal_sprite"],
        ["Create Event", "Step Event", "scr_handle_hit()", "Alarm 1/2/3 Events"]),
    ("BU", "obj_bullet",
        ["move_speed = 6", "flash_timer = 0.1"],
        ["Create Event", "Step Event", "Collision Event (obj_enemy)"]),
])

rl.row([
    ("EX", "obj_explosion", [], ["Create Event", "Step Event", "Alarm 0 Event"]),
    ("PUS", "obj_power_up_spawner", ["min_interval = 8", "max_interval = 15", "time_until_next"],
        ["Create Event", "Step Event"]),
    ("PU", "obj_power_up", ["fall_speed = 1"], ["Step Event", "Collision Event (obj_player)"]),
])

rl.row([
    ("FC", "obj_formation_controller",
        ["move_speed = 4.5", "max_move_speed = 7", "speed_ramp_per_edge = 1.2", "bonus_speed_multiplier = 1.8",
         "step_down = 0.5", "x_boundary = 8", "direction = 1", "starting_move_speed"],
        ["scr_formation_mode_active()  (global Script)", "Create Event", "Step Event", "scr_reset_formation()"]),
])

rects = rl.rects
H = rl.cursor_y + 150
s = head(W, H, "Kestrel Watch (GameMaker Port) - Class Diagram", "Every object, by its instance variables and Events - GameMaker has no Inspector-wired fields, so objects connect via with() instead of held references")
s += rl.s_body
s += conn(rects["ES"], rects["EN"], "«instance_create_layer»", dashed=True, bend=(0, 20))
s += conn(rects["EN"], rects["EX"], "«instance_create_layer»", dashed=True)
s += conn(rects["PL"], rects["BU"], "«instance_create_layer»", dashed=True, bend=(55, 0))
s += conn(rects["PUS"], rects["PU"], "«instance_create_layer»", dashed=True, bend=(-20, 24))
s += foot(W, H, [
    "No aggregation lines: GameManager/FormationController/EnemySpawner are reached via `with (obj_x) { ... }`, not a held reference field, so there's",
    "no equivalent of Unity's GameManager.spawner or Godot's @export var spawner to draw as a line - this is a genuine, not merely cosmetic, structural difference.",
    "global.enemies_remaining, has_won, has_lost, game_active, game_started, lives, score, wave, total_waves, next_wave_requested,",
    "wave_message_time_left, start_frame, step_count - the shared game state every object reads, owned by no single object.",
    "Dashed arrow = dependency - «instance_create_layer» (GameMaker's runtime object-creation call).",
])
save("diagram_gamemaker_class_kestrelwatch", s, width=2200)

# ============================================================================
# ACTIVITY DIAGRAMS
# ============================================================================

# ---- A1: Title & Start -----------------------------------------------------
W, H = 900, 760
s = head(W, H, "Activity (GameMaker) - Title Screen & Start", "obj_game_manager's Draw GUI/Step Events, obj_player's fire guard")
s += start(450, 94) + arrow_down(450, 106, 132)
s += box(190, 134, 520, 60, "TITLE SCREEN SHOWING", ["obj_game_manager Draw GUI: \"Kestrel Watch\"", "\"Press SPACE to begin your watch\" - centered, fades in over 0.5s"])
s += arrow_down(450, 194, 224)
s += diamond(450, 226, 320, 92, "keyboard_check_pressed", "(vk_space) this step?")
s += self_loop(450, 226, 320, 92, "No - keep waiting")
s += arrow_down(450, 318, 350) + label(470, 338, "Yes", anchor="start")
s += box(170, 352, 560, 118, "START THE RUN", ["global.game_active = true", "global.start_step = global.step_count  (obj_player checks this so the", "  very press that starts the game can't also fire a bullet)", "audio_play_sound(snd_game_start, ...)"])
s += arrow_down(450, 470, 500)
s += box(190, 502, 520, 56, "with (obj_enemy_spawner) scr_spawn_enemies() - Wave 1", ["5 enemies placed - see the Wave Spawn activity diagram"])
s += arrow_down(450, 558, 588)
s += end(450, 602)
s += foot(W, H, [
    "global.step_count is incremented in obj_game_manager's Begin Step Event, guaranteed to run before any object's own Step Event the same tick.",
    "GDD: Core Gameplay (\"title screen\" stretch feature). Test Plan: Section 1.",
])
save("diagram_gamemaker_activity_title_start", s, width=1000)

# ---- A2: Wave Spawn ---------------------------------------------------------
W, H = 1020, 900
s = head(W, H, "Activity (GameMaker) - Spawning a Wave", "obj_enemy_spawner's scr_spawn_enemies() - called at game start and after every wave clears")
s += start(510, 94) + arrow_down(510, 106, 132)
s += box(230, 134, 560, 56, "scr_spawn_enemies() CALLED", ["global.enemies_remaining = 4 + wave   (count grows each wave)"])
s += arrow_down(510, 190, 218)
s += diamond(510, 220, 300, 90, "wave mod 2 == 0", "(even wave)?")
s += box(690, 234, 300, 76, "FORMATION MODE", ["scr_formation_mode_active()", "= true - enemies march together"])
s += arrow_right(670, 688, 262) + label(700, 224, "Yes")
s += arrow_down(510, 310, 338) + label(460, 330, "No")
s += box(210, 340, 600, 60, "LANE MODE (the default)", ["each enemy descends independently down its own lane"])
s += arrow_down(510, 400, 430)
s += box(160, 432, 700, 122, "PER-ENEMY SETUP (every enemy, either mode)", ["color striped red/pink by spawn order (_i mod 2)", "point_value = irandom_range(5, 15)", "speed_y *= random_range(0.75, 1.3) - APPLIED HERE, not obj_enemy's Create -", "  GameMaker's instance_create_layer() runs Create BEFORE this script can set speed_y"])
s += arrow_down(510, 554, 584)
s += diamond(510, 586, 340, 96, "last enemy in this wave,", "AND wave was even?")
s += box(700, 604, 290, 82, "BONUS ENEMY", ["gold tint, 50 pts, spawns behind the row", "via alarm[0], is_bonus = true -", "moves entirely on its own once it appears"])
s += arrow_right(680, 698, 636) + label(710, 602, "Yes")
s += arrow_down(510, 682, 742) + label(495, 702, "No - normal enemy", anchor="end")
s += end(510, 756)
s += foot(W, H, [
    "The speed-variance ordering note is a genuine GameMaker execution-order fact, not a stylistic choice - see obj_enemy_spawner's note in the Complete Codebase.",
    "GDD: Core Gameplay, World & Characters. Test Plan: Sections 5, 6, 7.",
])
save("diagram_gamemaker_activity_wave_spawn", s, width=1100)

# ---- A3: Shooting & Collision -----------------------------------------------
W, H = 1040, 1000
s = head(W, H, "Activity (GameMaker) - Shooting & Collision Resolution", "obj_player fires; obj_bullet and obj_shield both resolve hits the same guarded way")
s += start(520, 94) + arrow_down(520, 106, 132)
s += diamond(520, 134, 420, 96, "Space held, cooldown done,", "game_active, not start_step?")
s += self_loop(520, 134, 420, 96, "No - keep waiting / reloading")
s += arrow_down(520, 230, 258) + label(540, 248, "Yes", anchor="start")
s += box(250, 260, 540, 76, "obj_bullet CREATED", ["instance_create_layer(..., obj_bullet), play shoot sound", "brief yellow blend + scale-up for ~0.1s (Create Event)"])
s += arrow_down(520, 336, 364)
s += box(250, 366, 540, 50, "Bullet travels upward each step (-Y)", [])
s += arrow_down(520, 416, 444)
s += diamond(520, 446, 460, 108, "Collision Event fires with an Enemy,", "AND !other.being_destroyed?")
s += self_loop(520, 446, 460, 108, "No contact yet - keep traveling")
s += arrow_right(750, 818, 500) + label(775, 460, "No - off top")
s += box(820, 472, 195, 56, "Bullet instance_destroy()'d", ["(missed)"])
s += arrow_down(520, 554, 584) + label(540, 572, "Yes - touches it", anchor="start")
s += box(190, 586, 660, 108, "HIT RESOLUTION (obj_bullet OR obj_shield - same pattern)", ["other.being_destroyed = true   <- stops a SECOND collider (Bullet or Shield)", "   from also registering this same enemy this same instant", "Enemy + Explosion/hit-effect shown, hit/damage sound plays", "scr_register_kill(point_value)  [Shield: scr_register_kill(0)]"])
s += arrow_down(520, 694, 724)
s += end(520, 738)
s += foot(W, H, [
    "being_destroyed is an explicit flag - GameMaker's Collision Event still fires on an invisible instance, so a visible/broken toggle alone isn't enough.",
    "GDD: Core Gameplay. Test Plan: Sections 2 and 8.",
])
save("diagram_gamemaker_activity_shoot_collide", s, width=1100)

# ---- A4: Restart -------------------------------------------------------------
W, H = 820, 760
s = head(W, H, "Activity (GameMaker) - Restart", "scr_reset_game() - the R key, only live once the game has ended")
s += start(410, 94) + arrow_down(410, 106, 132)
s += diamond(410, 134, 300, 92, "has_won or has_lost,", "AND R key pressed?")
s += self_loop(410, 134, 300, 92, "No - R does nothing yet")
s += arrow_down(410, 226, 254) + label(430, 244, "Yes", anchor="start")
s += box(110, 256, 600, 140, "scr_reset_game()", ["score = 0, lives = 3, wave = 1, title_start_time reset", "has_won = has_lost = false, win_lose_start_time = -1", "with (obj_shield) scr_reset_shield() (hits, color, reactivated)", "with (obj_formation_controller) scr_reset_formation()", "with (obj_enemy_spawner) scr_clear_enemies() then scr_spawn_enemies()"])
s += arrow_down(410, 396, 426)
s += box(190, 428, 440, 56, "Fresh Wave 1 on screen", ["same as the original game start"])
s += arrow_down(410, 484, 514)
s += end(410, 528)
s += foot(W, H, [
    "GDD: Core Gameplay. Test Plan: Section 4 (also exercised again by every section that restarts between runs).",
])
save("diagram_gamemaker_activity_restart", s, width=900)

# ---- A5: Power-Up Lifecycle -------------------------------------------------
W, H = 820, 900
s = head(W, H, "Activity (GameMaker) - Power-Up Lifecycle", "obj_power_up_spawner, obj_power_up, obj_player's scr_activate_rapid_fire()")
s += start(410, 94) + arrow_down(410, 106, 132)
s += box(130, 134, 560, 56, "obj_power_up_spawner waits", ["random_range(min_interval, max_interval) seconds"])
s += arrow_down(410, 190, 218)
s += box(150, 220, 520, 56, "instance_create_layer(..., obj_power_up)", ["falls at fall_speed toward the bottom of the screen"])
s += arrow_down(410, 276, 304)
s += diamond(410, 306, 340, 96, "reaches the Player", "before falling off-screen?")
s += box(570, 318, 220, 72, "Falls off screen", ["instance_destroy()'d,", "nothing happens"])
s += arrow_right(580, 570, 354) + label(585, 316, "No")
s += arrow_down(410, 402, 430) + label(430, 420, "Yes")
s += box(150, 432, 520, 70, "COLLECTED", ["obj_power_up instance_destroy()'d on contact", "with (other) scr_activate_rapid_fire(5) called"])
s += arrow_down(410, 502, 530)
s += box(150, 532, 520, 72, "RAPID FIRE ACTIVE (5 seconds)", ["fire_cooldown_max temporarily 0.05", "(from its normal 0.2)"])
s += arrow_down(410, 604, 632)
s += box(150, 634, 520, 56, "Alarm 0 Event fires", ["fire_cooldown_max restored automatically"])
s += arrow_down(410, 690, 718)
s += end(410, 732)
s += foot(W, H, [
    "GDD: Core Gameplay, World & Characters (\"salvaged signal-boost tech\"). Test Plan: Section 9.",
])
save("diagram_gamemaker_activity_powerup", s, width=900)

# ============================================================================
# STATE DIAGRAMS
# ============================================================================

# ---- S1: Overall Game State --------------------------------------------------
W, H = 1180, 560
s = head(W, H, "State (GameMaker) - Overall Game (obj_game_manager / global.*)", "The state every other diagram in this document ultimately feeds into or out of")
rects = {}
b, r = stateBox(40, 230, 190, 80, "Title", ["global.game_active = false"]); s += b; rects["title"] = r
b, r = stateBox(320, 230, 210, 80, "Playing", ["global.game_active = true"]); s += b; rects["play"] = r
b, r = stateBox(620, 110, 220, 80, "Won", ["global.has_won = true", "fading in"]); s += b; rects["won"] = r
b, r = stateBox(620, 350, 220, 80, "Lost", ["global.has_lost = true", "fading in"]); s += b; rects["lost"] = r
b, r = stateBox(940, 230, 200, 80, "Restarting", ["scr_reset_game()"]); s += b; rects["restart"] = r
s += conn(rects["title"], rects["play"], "Space pressed", bend=-20, label_off=(0, -55))
s += conn(rects["play"], rects["won"], "enemies_remaining<=0, wave==total_waves", bend=(-95, -75), label_off=(-55, -33))
s += conn(rects["play"], rects["lost"], "lives<=0", bend=10, label_off=(45, -8))
s += conn(rects["won"], rects["restart"], "R pressed", bend=-20, label_off=(25, -15))
s += conn(rects["lost"], rects["restart"], "R pressed", bend=20, label_off=(25, 15))
s += conn(rects["restart"], rects["play"], "scr_spawn_enemies()\nWave 1", bend=(0, -25), label_off=(0, -25))
s += foot(W, H, [
    "Identical shape to the Unity/Godot version - this state machine is the one thing every engine's port keeps byte-for-byte equivalent.",
    "GDD: Core Gameplay. Test Plan: Sections 1, 3, 4, 10.",
])
save("diagram_gamemaker_state_game", s, width=1250)

# ---- S2: Formation Movement State ----------------------------------------------
W, H = 1200, 420
s = head(W, H, "State (GameMaker) - Formation Movement (obj_formation_controller)", "Only active on even-numbered waves (scr_formation_mode_active())")
rects = {}
b, r = stateBox(60, 150, 260, 100, "Marching Right", ["direction = +1"]); s += b; rects["right"] = r
b, r = stateBox(470, 150, 260, 100, "Step Down", ["y += step_down,", "move_speed = min(move_speed *", "  speed_ramp_per_edge, max_move_speed)"]); s += b; rects["step"] = r
b, r = stateBox(880, 150, 260, 100, "Marching Left", ["direction = -1"]); s += b; rects["left"] = r
s += conn(rects["right"], rects["step"], "next_x > x_boundary", label_off=(0, -18))
s += conn(rects["step"], rects["left"], "direction reversed", label_off=(0, -18))
s += conn(rects["left"], rects["step"], "next_x < -x_boundary", bend=60, label_off=(0, 18))
s += conn(rects["step"], rects["right"], "direction reversed", bend=-60, label_off=(0, -18))
s += foot(W, H, [
    "The bonus enemy (is_bonus) runs a completely separate copy of this same state machine, with its own bonus_direction - see the Complete Codebase.",
    "GDD: World & Characters (\"Kestrel Watch\" formation enemies). Test Plan: Section 7.",
])
save("diagram_gamemaker_state_formation", s, width=1260)

# ---- S3: Shield State ---------------------------------------------------------
W, H = 1180, 560
s = head(W, H, "State (GameMaker) - A Single Shield (obj_shield)", "hits_remaining counts down; scr_reset_game() restores every Shield to Intact")
rects = {}
b, r = stateBox(40, 200, 230, 90, "Intact", ["hits_remaining = starting value", "original image_blend"]); s += b; rects["intact"] = r
b, r = stateBox(360, 200, 230, 90, "Damaged", ["hits_remaining decreasing", "damage_colors[...] shown"]); s += b; rects["dmg"] = r
b, r = stateBox(680, 200, 230, 90, "Destroyed", ["hits_remaining <= 0", "visible = false", "being_destroyed = true"]); s += b; rects["dead"] = r
s += conn(rects["intact"], rects["dmg"], "Collision Event with an Enemy", label_off=(0, -60))
s += self_loop_box(rects["dmg"], "another hit (color advances)")
s += conn(rects["dmg"], rects["dead"], "hits_remaining reaches 0", label_off=(0, -60))
s += conn(rects["dead"], rects["intact"], "with (obj_shield) scr_reset_shield()", bend=(0, 220), label_off=(0, 35))
s += foot(W, H, [
    "visible is toggled, never instance_destroy()'d - so there's still a live instance for scr_reset_game() to find (via with (obj_shield)) and reactivate.",
    "GDD: World & Characters (\"Kestrel's point-defense\"). Test Plan: Sections 4 and 8.",
])
save("diagram_gamemaker_state_shield", s, width=1250)

# ---- S4: Player Fire-Rate State ------------------------------------------------
W, H = 1000, 360
s = head(W, H, "State (GameMaker) - Player Fire Rate (obj_player)", "fire_cooldown_max, driven by obj_power_up")
rects = {}
b, r = stateBox(60, 170, 280, 90, "Normal", ["fire_cooldown_max = 0.2"]); s += b; rects["norm"] = r
b, r = stateBox(660, 170, 280, 90, "Rapid Fire", ["fire_cooldown_max = 0.05", "for 5 seconds (alarm[0])"]); s += b; rects["rapid"] = r
s += conn(rects["norm"], rects["rapid"], "power-up collected - with (other) scr_activate_rapid_fire(5)", bend=(0, -60), label_off=(0, -20))
s += conn(rects["rapid"], rects["norm"], "alarm[0] reaches 0 (Alarm 0 Event restores it)", bend=(0, 60), label_off=(0, 20))
s += foot(W, H, [
    "GDD: World & Characters (\"salvaged signal-boost tech\"). Test Plan: Section 9.",
])
save("diagram_gamemaker_state_firerate", s, width=950)

print("done")
