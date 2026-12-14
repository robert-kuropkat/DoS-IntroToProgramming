extends Node2D
 
var _starting_scale: Vector2
 
func _ready() -> void:
	_starting_scale = scale
	get_tree().create_timer(0.3).timeout.connect(queue_free)
 
func _process(delta: float) -> void:
	# Proportional to _starting_scale, not a fixed absolute addition - see the
	# class note above for why a fixed addition breaks once the root's
	# starting scale is small (as the project's sprite-scale convention
	# requires), rather than the Godot default of (1, 1).
	scale += _starting_scale * delta * 2.0
	
