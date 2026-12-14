extends Area2D
class_name Player
 
@export var bullet_scene: PackedScene
@export var fire_cooldown_max: float = 0.2
@export var bullet_y_offset: float = 0.7
@export var fire_audio: AudioStreamPlayer
 
@export var sprite_default: Texture2D
@export var sprite_left: Texture2D
@export var sprite_right: Texture2D
@export var sprite_up: Texture2D
@export var sprite_down: Texture2D
@export var walking_beep: AudioStreamPlayer
@export var x_boundary: float = 8.0
@export var y_boundary: float = 4.5
 
var _fire_cooldown: float = 0.0
var _blink_time: float = 0.0
var _speed: float = 3.0
 
@onready var _sprite: Sprite2D = $Sprite2D
 
func _ready() -> void:
	_sprite.texture = sprite_default
 
func _process(delta: float) -> void:
	_handle_movement(delta)
	_handle_firing(delta)
 
# --- MOVEMENT ---
func _handle_movement(delta: float) -> void:
	var h := 0.0
	var v := 0.0
	if Input.is_key_pressed(KEY_RIGHT): h = 1.0
	if Input.is_key_pressed(KEY_LEFT): h = -1.0
	if Input.is_key_pressed(KEY_UP): v = 1.0
	if Input.is_key_pressed(KEY_DOWN): v = -1.0
 
	# Godot's Y axis grows downward, so -v keeps "up arrow" feeling like up.
	position += Vector2(h, -v) * _speed * delta
	position.x = clampf(position.x, -x_boundary, x_boundary)
	position.y = clampf(position.y, -y_boundary, y_boundary)
 
	var moving := h != 0.0 or v != 0.0
	if moving:
		_blink_time += delta
		_sprite.visible = int(_blink_time * 6) % 2 == 0
		if not walking_beep.playing:
			walking_beep.play()
 
		if h > 0: _sprite.texture = sprite_right
		elif h < 0: _sprite.texture = sprite_left
		elif v > 0: _sprite.texture = sprite_up
		else: _sprite.texture = sprite_down
	else:
		_sprite.visible = true
		_blink_time = 0.0
		walking_beep.stop()
		_sprite.texture = sprite_default
 
# --- FIRING ---
func _handle_firing(delta: float) -> void:
	_fire_cooldown -= delta
	if Input.is_action_just_pressed("ui_select") \
	and GameManager.game_active \
	and Engine.get_process_frames() != GameManager.start_frame \
	and _fire_cooldown <= 0.0:
		var new_bullet := bullet_scene.instantiate()
		new_bullet.position = position + Vector2(0, -bullet_y_offset) # -Y is "up" in Godot's screen space
		get_tree().current_scene.add_child(new_bullet)
		_fire_cooldown = fire_cooldown_max
		fire_audio.play()
 
func activate_rapid_fire(duration: float) -> void:
	var original := fire_cooldown_max
	fire_cooldown_max = 0.05
	await get_tree().create_timer(duration).timeout
	fire_cooldown_max = original
