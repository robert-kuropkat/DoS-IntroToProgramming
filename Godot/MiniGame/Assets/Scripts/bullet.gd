extends Area2D
class_name Bullet
 
@export var speed:     float = 6.0
@export var hit_sound: AudioStream
 
var _flash_timer: float = 0.0
@onready var _sprite: Sprite2D = $Sprite2D
 
func _ready() -> void:
	_sprite.modulate = Color.YELLOW
	scale *= 1.3
	_flash_timer = 0.1
	area_entered.connect(_on_area_entered)
 
func _process(delta: float) -> void:
	position.y -= speed * delta
	if position.y < -6.0:
		queue_free()
 
	if _flash_timer > 0.0:
		_flash_timer -= delta
		if _flash_timer <= 0.0:
			_sprite.modulate = Color.WHITE
			scale /= 1.3
 
func _on_area_entered(other: Area2D) -> void:
	var enemy := other as Enemy
	if enemy == null or enemy.is_being_destroyed:
		return
 
	enemy.is_being_destroyed = true
	var sfx := AudioStreamPlayer.new()
	get_tree().current_scene.add_child(sfx)
	sfx.stream = hit_sound
	sfx.finished.connect(sfx.queue_free)
	sfx.play()
	GameManager.register_kill(enemy.point_value)
	enemy.handle_hit()
	queue_free()
