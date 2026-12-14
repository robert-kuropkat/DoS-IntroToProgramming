extends CanvasLayer
 
@export var score_label: Label
@export var lives_label: Label
@export var wave_label: Label
 
func _process(_delta: float) -> void:
	score_label.text = "Score: %d" % GameManager.score
	lives_label.text = "Lives: %d" % GameManager.lives
	wave_label.text = "Wave: %d of %d" % [GameManager.wave, GameManager.total_waves]
