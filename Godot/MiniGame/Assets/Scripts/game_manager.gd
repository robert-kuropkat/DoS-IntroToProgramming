extends Node
class_name GameManager

# Shared game state, reachable from every script with no instance needed.
# Godot 4.3+ supports `static var` directly on a class, so every other
# script reaches this state as GameManager.score, GameManager.wave, etc.
# with no autoload singleton needed.
static var enemies_remaining:      int   =  5
static var has_won:                bool  =  false
static var has_lost:               bool  =  false
static var game_active:            bool  =  false
static var game_started:           bool  =  false
static var lives:                  int   =  3
static var score:                  int   =  0
static var wave:                   int   =  1
static var total_waves:            int   =  3
static var next_wave_requested:    bool  =  false
static var wave_message_time_left: float =  0.0
static var start_frame:            int   = -1      # the process frame Space started the game - see player.gd
static var win_lose_start_time:   float = -1.0
static var title_start_time:      float = -1.0

# Set in _ready() - lets the static functions below reach the exported
# refs (spawner, banner_label, sounds) without needing an instance passed in.
static var instance: GameManager = null

@export var spawner:              EnemySpawner
@export var formation_controller: FormationController # wired from the first draft - if left 
													  # unassigned, wave-2+ speed resets silently 
													  # won't happen on restart
@export var banner_label:         Label               # title/win/lose/wave-message text - one Label 
													  # this function's text/alpha drives every frame
@export var sfx_player:           AudioStreamPlayer
@export var life_lost_sound:      AudioStream
@export var game_over_sound:      AudioStream
@export var game_start_sound:     AudioStream
@export var win_sound:            AudioStream
@export var wave_clip:            AudioStream

func _ready() -> void:
	instance = self
	_reset_state()

func _now() -> float:
	return Time.get_ticks_msec() / 1000.0
	
func _reset_state() -> void:
	wave                =  1
	enemies_remaining   =  4 + wave
	lives               =  3
	score               =  0
	total_waves         =  3
	win_lose_start_time = -1.0
	title_start_time    =  _now()
	next_wave_requested =  false
	has_won             =  false
	has_lost            =  false
	game_active         =  false
	game_started        =  false
	
func _process(delta: float) -> void:
	# Title screen gate - nothing else runs until Space is pressed. The very
	# first wave is spawned from here, not from EnemySpawner itself, so the
	# title screen and Wave 1 are never out of sync.
	if not game_started:
		if Input.is_action_just_pressed("ui_select"):
			game_started = true
			game_active  = true
			start_frame  = Engine.get_process_frames() # so player.gd can tell this Space press apart 
													   # from a fire input
			sfx_player.stream = game_start_sound
			sfx_player.play()
			spawner.spawn_enemies()
		_update_banner()
		return
	
	if not game_active and Input.is_action_just_pressed("restart"):
		reset_game()
	
	if next_wave_requested:
		next_wave_requested = false
		spawner.clear_enemies() # lessons-learned: always clear before spawning, on every path - see note above
		spawner.spawn_enemies()
		wave_message_time_left = 1.0
		
	if wave_message_time_left > 0.0:
		wave_message_time_left -= delta
		
	_update_banner()

# A default parameter value lets one function cover both shapes: "a kill"
# worth the ordinary default 10 points, and "a kill worth a specific,
# passed-in amount" (a bonus enemy's point_value) - no second function needed.
static func register_kill(points: int = 10) -> void:
	enemies_remaining -= 1
	score             += points
	if enemies_remaining <= 0:
		_wave_cleared()

static func register_escape() -> void:
	lives -= 1
	enemies_remaining -= 1
	if lives <= 0:
		win_lose_start_time        = instance._now()
		has_lost                   = true
		game_active                = false
		instance.sfx_player.stream = instance.game_over_sound
		instance.sfx_player.play()
	elif enemies_remaining <= 0:
		_wave_cleared()
	else:
		instance.sfx_player.stream = instance.life_lost_sound
		instance.sfx_player.play()

static func _wave_cleared() -> void:
	if wave >= total_waves:
		win_lose_start_time        = instance._now()
		has_won                    = true
		game_active                = false
		instance.sfx_player.stream = instance.win_sound
		instance.sfx_player.play()
	else:
		wave                      += 1
		enemies_remaining          = 4 + wave
		next_wave_requested        = true
		instance.sfx_player.stream = instance.wave_clip
		instance.sfx_player.play()

func reset_game() -> void:
	spawner.clear_enemies()

	# Shields are pre-placed, not spawned, so a restart has to put each one
	# back the way it was found rather than re-instantiating it.
	# get_nodes_in_group() returns every node in the group regardless of
	# visible/monitoring state, so a fully-destroyed (deactivated) Shield is
	# found and restored correctly here - built in from the first draft.
	for shield in get_tree().get_nodes_in_group("shields"):
		shield.reset_shield()
		
	if formation_controller != null:
		formation_controller.reset_formation()
		
	score                  =  0
	lives                  =  3
	wave                   =  1
	enemies_remaining      =  4 + wave
	wave_message_time_left =  0.0
	win_lose_start_time    = -1.0
	title_start_time       = -1.0
	has_won                =  false
	has_lost               =  false
	next_wave_requested    =  false
	game_active            =  true
	start_frame            =  Engine.get_process_frames()
	
	spawner.spawn_enemies()

# One Label whose text/alpha this function drives every frame - the title,
# win/lose, and wave-message text all share it, one state at a time.
func _update_banner() -> void:
	if banner_label == null:
		return
	
	if not game_started:
		var fade := clampf((_now() - title_start_time) / 0.5, 0.0, 1.0)
		banner_label.modulate.a = fade
		banner_label.text = "Kestrel Watch\nPress SPACE to begin your watch"
		return
	
	if has_won or has_lost:
		var fade := clampf((_now() - win_lose_start_time) / 0.5, 0.0, 1.0)
		banner_label.modulate.a = fade
	else:
		banner_label.modulate.a = 1.0
	
	if has_won:
		banner_label.text = "You Win! Press R to Restart"
	elif has_lost:
		banner_label.text = "Game Over - Press R to Restart"
	elif wave_message_time_left > 0.0:
		banner_label.text = "Wave %d!" % wave
	else:
		banner_label.text = ""
	
	
	
	
