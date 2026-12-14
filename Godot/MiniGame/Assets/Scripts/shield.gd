extends Area2D
class_name Shield
 
@export var hits_remaining: int = 3
@export var damage_colors: Array[Color] = [] # one entry per hit taken, brightest/least-damaged first
 
@onready var _sprite: Sprite2D = $Sprite2D
 
var _starting_hits: int
var _starting_color: Color
 
func _ready() -> void:
	add_to_group("shields")
	_starting_hits = hits_remaining
	if _sprite != null:
		_starting_color = _sprite.modulate
	area_entered.connect(_on_area_entered)
 
func _on_area_entered(other: Area2D) -> void:
	var enemy := other as Enemy
	if enemy == null or enemy.is_being_destroyed:
		return # already being handled by a Bullet (or another Shield) this same frame - see bullet.gd/enemy.gd
 
	enemy.is_being_destroyed = true
	enemy.queue_free()
	GameManager.register_kill(0) # no points - the shield earned this kill, not the player
	hits_remaining -= 1
 
	if _sprite != null and damage_colors.size() > 0:
		var color_index: int = clampi(damage_colors.size() - hits_remaining, 0, damage_colors.size() - 1)
		_sprite.modulate = damage_colors[color_index]
 
	if hits_remaining <= 0:
		visible = false
		# set_deferred, not a direct assignment: this runs from inside the
		# area_entered signal itself, and Godot blocks monitoring/monitorable
		# from being changed synchronously during that signal's own physics
		# callback - direct assignment here throws "Function blocked during
		# in/out signal" and never actually turns the Shield off. set_deferred
		# queues the change for right after physics processing finishes instead.
		set_deferred("monitoring", false)
		set_deferred("monitorable", false)
		set_process(false)
 
# Called by GameManager.reset_game() - puts this Shield back the way
# _ready() first found it rather than re-instantiating it.
func reset_shield() -> void:
	hits_remaining = _starting_hits
	if _sprite != null:
		_sprite.modulate = _starting_color
	visible = true
	monitoring = true
	monitorable = true
	set_process(true)
