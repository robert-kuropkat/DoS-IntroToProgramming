extends Node
class_name EnemySpawner
 
@export var enemy_scene:       PackedScene
@export var bonus_spawn_delay: float = 0.75

# One-shot Timer child, started/stopped explicitly. Using a real, stoppable
# Timer (not an un-cancellable await) is what lets clear_enemies() cancel a
# pending bonus-enemy spawn before it can fire into the wrong wave.
@onready var bonus_timer: Timer = $BonusTimer
 
var _pending_bonus_pos: Vector2
 
func _ready() -> void:
	bonus_timer.one_shot = true
	bonus_timer.timeout.connect(_on_bonus_timer_timeout)
 
func clear_enemies() -> void:
	# Cancel any pending bonus-enemy timer BEFORE destroying the rest of the
	# group - see the class note above for why this matters.
	if not bonus_timer.is_stopped():
		bonus_timer.stop()
 
	for enemy in get_tree().get_nodes_in_group("enemies"):
		enemy.queue_free()
 
func spawn_enemies() -> void:
	var count: int = 4 + GameManager.wave
	var has_bonus_enemy: bool = GameManager.wave % 2 == 0
 
	for enemy_index in range(count):
		# The bonus enemy (the last slot, even waves only) doesn't spawn here -
		# see _on_bonus_timer_timeout() below.
		if has_bonus_enemy and enemy_index == count - 1:
			continue
 
		var pos := Vector2((-3.0 - GameManager.wave) + enemy_index * 2.0, -3.5)
		var new_enemy: Enemy = enemy_scene.instantiate()
		new_enemy.position = pos
		new_enemy.speed = 1.5 + (GameManager.wave - 1) * 0.5
		new_enemy.point_value = randi_range(5, 15) # scoring variety

		# Alternating striped-row coloring, by spawn slot - simple shades so it
		# reads as a pattern, not noise.
		var sprite: Sprite2D = new_enemy.get_node("Sprite2D")
		sprite.modulate = Color(0.8, 0.1, 0.2) if enemy_index % 2 == 0 else Color(0.95, 0.4, 0.5)
 
		get_tree().current_scene.add_child(new_enemy)
 
	if has_bonus_enemy:
		_pending_bonus_pos = Vector2((-3.0 - GameManager.wave) + (count - 1) * 2.0, -3.5)
		bonus_timer.start(bonus_spawn_delay)
 
	GameManager.enemies_remaining = count # counted now even though the bonus enemy hasn't spawned yet
 
# A bonus enemy - the last slot in every even-numbered wave, worth more
# points, using the exact same Enemy scene rather than a second one. It
# spawns a short delay after the rest of the row, at the SAME row height,
# not above it - that delay is what makes it genuinely start behind the
# formation's action for a moment. Once it joins, it moves entirely on its
# own (see formation_controller.gd) - never tied to the regular formation's
# shared marching cycle at all, from the first draft.
func _on_bonus_timer_timeout() -> void:
	var new_enemy: Enemy = enemy_scene.instantiate()
	new_enemy.position = _pending_bonus_pos
	new_enemy.point_value = 50
	new_enemy.is_bonus = true # tells FormationController to march this one independently - see enemy.gd/formation_controller.gd
 
	# The bonus enemy's base sprite is the white/neutral flash texture, not
	# the baked-color normal one - a modulate tint only MULTIPLIES a
	# texture's existing pixels, so a baked-red sprite could never read as
	# gold no matter the tint. Starting from white here avoids that trap
	# from the first draft.
	var sprite: Sprite2D = new_enemy.get_node("Sprite2D")
	sprite.texture = new_enemy.flash_texture
	sprite.modulate = Color(1.0, 0.85, 0.2) # gold
 
	get_tree().current_scene.add_child(new_enemy)
