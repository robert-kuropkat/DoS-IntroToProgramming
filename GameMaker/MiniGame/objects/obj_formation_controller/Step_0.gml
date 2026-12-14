if (  !scr_formation_mode_active() 
   || !global.game_active)           exit;
if (instance_number(obj_enemy) == 0) exit;

var _hit_edge = false;
with (obj_enemy)
{
    if (is_bonus) continue;
    var _next_x = x + other.move_direction * other.move_speed * (delta_time / 1000000);
    if (  _next_x < 0 
	   || _next_x > other.x_boundary) _hit_edge = true;
}

with (obj_enemy)
{
    if (is_bonus)
    {
        var _bonus_dx = bonus_direction * other.move_speed * other.bonus_speed_multiplier * (delta_time / 1000000);
        var _next_x   = x + _bonus_dx;
        if (  _next_x < 0 
		   || _next_x > other.x_boundary)
        {
            bonus_direction *= -1;
            y               += other.step_down;
            x                = clamp(x, 0, other.x_boundary);
        } else { x += _bonus_dx; }
    }
    else if (_hit_edge)
    {
        y += other.step_down;
        x  = clamp(x, 0, other.x_boundary);
    } else {
        x += other.move_direction * other.move_speed * (delta_time / 1000000);
        x  = clamp(x, 0, other.x_boundary);
    }

    if (y > 900)
    {
        scr_register_escape();
        instance_destroy();
    }
}

if (_hit_edge)
{
    move_direction *= -1;
    move_speed      = min(move_speed * speed_ramp_per_edge, max_move_speed);
}
