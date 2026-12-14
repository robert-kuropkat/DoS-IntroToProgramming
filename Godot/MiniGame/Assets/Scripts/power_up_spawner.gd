extends Node
 
@export var power_up_scene: PackedScene
@export var min_interval: float = 8.0
@export var max_interval: float = 15.0
 
var _time_until_next: float
 
func _ready() -> void:
	_time_until_next = randf_range(min_interval, max_interval)
 
func _process(delta: float) -> void:
	if not GameManager.game_active:
		return
 
	_time_until_next -= delta
	if _time_until_next <= 0.0:
		var power_up := power_up_scene.instantiate()
		power_up.position = Vector2(randf_range(-3.0, 3.0), -4.0)
		get_tree().current_scene.add_child(power_up)
		_time_until_next = randf_range(min_interval, max_interval)
