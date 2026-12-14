extends Area2D
 
@export var fall_speed: float = 1.0
 
func _ready() -> void:
	area_entered.connect(_on_area_entered)
 
func _process(delta: float) -> void:
	position.y += fall_speed * delta
	if position.y > 6.0:
		queue_free()
 
func _on_area_entered(other: Area2D) -> void:
	var player := other as Player
	if player == null:
		return
	player.activate_rapid_fire(5.0)
	queue_free()
