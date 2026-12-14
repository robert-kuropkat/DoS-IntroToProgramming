extends Area2D
class_name Enemy
 
@export var speed: float = 1.5
@export var point_value: int = 10
@export var explosion_scene: PackedScene
@export var flash_texture: Texture2D
 
var is_bonus: bool = false # flags the bonus enemy so FormationController marches IT faster/independently
var bonus_direction: int = 1 # the bonus enemy's OWN left-right direction, independent of the group's shared one
var is_being_destroyed: bool = false # closes the double-kill race between a Bullet and a Shield hitting the same Enemy the same frame - see the class note above
 
var _normal_texture: Texture2D
@onready var _sprite: Sprite2D = $Sprite2D
 
func _ready() -> void:
	_normal_texture = _sprite.texture
	add_to_group("enemies")
 
	# Per-enemy speed variety on top of EnemySpawner's wave-based base speed -
	# only applies to lane descent; formation members all share
	# FormationController's one move_speed instead, so this is skipped during
	# formation mode (the bonus enemy included - it still goes through
	# FormationController's own speed, just independently; is_bonus is not a
	# special case here).
	if not FormationController.formation_mode_active():
		speed *= randf_range(0.75, 1.3)
 
func _process(delta: float) -> void:
	if not GameManager.game_active:
		return
	if FormationController.formation_mode_active():
		return # FormationController moves every member itself, bonus enemy included - see formation_controller.gd
 
	position.y += speed * delta
	if position.y > 6.0:
		GameManager.register_escape()
		queue_free()
 
# A short flicker (flash/normal/flash) across 0.1 seconds, instead of one
# flat swap.
func handle_hit() -> void:
	var explosion := explosion_scene.instantiate()
	get_tree().current_scene.add_child(explosion)
	explosion.position = position
 
	_sprite.texture = flash_texture
	await get_tree().create_timer(0.03).timeout
	_sprite.texture = _normal_texture
	await get_tree().create_timer(0.03).timeout
	_sprite.texture = flash_texture
	await get_tree().create_timer(0.04).timeout
	queue_free()
