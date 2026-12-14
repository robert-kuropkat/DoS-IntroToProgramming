extends Node
class_name FormationController
 
# Even waves march in formation; odd waves use enemy.gd's own independent
# lane descent - a pure function of GameManager.wave, so it needs no
# instance reference to call.
static func formation_mode_active() -> bool:
	return GameManager.wave % 2 == 0
 
# x_boundary must stay wider than EnemySpawner's own spawn spread (half-
# width 3 + wave, so 5 on wave 2) or every member starts outside it and the
# formation free-falls on frame one instead of marching. 8 gives a few
# extra seconds of real marching before the first step-down.
@export var move_speed: float = 4.5
@export var max_move_speed: float = 7.0 # moveSpeed never escalates past this, regardless of how many edges it hits - built in from day one, see the class note above
@export var speed_ramp_per_edge: float = 1.2 # multiplier applied to move_speed each time the formation hits an edge
@export var bonus_speed_multiplier: float = 1.8 # how much faster the bonus enemy marches than everyone else in its group
@export var step_down: float = 0.5
@export var x_boundary: float = 8.0
 
var _direction: int = 1
var _starting_move_speed: float
 
func _ready() -> void:
	_starting_move_speed = move_speed
 
func _process(delta: float) -> void:
	if not formation_mode_active() or not GameManager.game_active:
		return
 
	var all_enemies := get_tree().get_nodes_in_group("enemies")
	if all_enemies.is_empty():
		return
 
	# Regular formation members share one direction/edge-check/step-down
	# cycle. The bonus enemy is NOT part of that cycle at all - see the
	# second loop below - so it's never paused waiting on the group, and it
	# can never get stuck even if every regular member has been destroyed.
	var hit_edge: bool = false
	for e in all_enemies:
		if e.is_bonus:
			continue
		var next_x: float = e.position.x + _direction * move_speed * delta
		if next_x > x_boundary or next_x < -x_boundary:
			hit_edge = true
 
	for e in all_enemies:
		if e.is_bonus:
			# Own direction, own speed, own edge check and step-down -
			# completely independent of the group above.
			var bonus_dx: float = e.bonus_direction * move_speed * bonus_speed_multiplier * delta
			var next_x: float = e.position.x + bonus_dx
			if next_x > x_boundary or next_x < -x_boundary:
				e.bonus_direction *= -1
				e.position.y += step_down
			else:
				e.position.x += bonus_dx
		elif hit_edge:
			e.position.y += step_down
		else:
			e.position.x += _direction * move_speed * delta
 
		if e.position.y > 6.0:
			GameManager.register_escape()
			e.queue_free()
 
	if hit_edge:
		_direction *= -1
		move_speed = minf(move_speed * speed_ramp_per_edge, max_move_speed)
 
# Called by GameManager.reset_game() - undoes the escalation above so a
# fresh run starts back at the tuned starting speed.
func reset_formation() -> void:
	move_speed = _starting_move_speed
	_direction = 1
