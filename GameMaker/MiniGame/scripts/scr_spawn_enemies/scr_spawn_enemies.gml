function scr_spawn_enemies()
{
    var _count           = 4 + global.wave;
    var _has_bonus_enemy = (global.wave mod 2 == 0);
	var _scale           = 100;   
	
    for (var _i = 0; _i < _count; _i++)
    {
        if (_has_bonus_enemy && _i == _count - 1) continue;
 
		var _x    = 800 + ((-3 - global.wave) + _i * 2) * _scale;
        var _y    = 100;
        var _inst = instance_create_layer(_x, _y, "Instances", obj_enemy);
 
        _inst.speed_y     = 1.5 + (global.wave - 1) * 0.5;
        if (!scr_formation_mode_active()) _inst.speed_y *= random_range(0.75, 1.3); 
        _inst.point_value = irandom_range(5, 15);
        _inst.image_blend = (_i mod 2 == 0) ? make_color_rgb(204, 26, 51) : make_color_rgb(242, 102, 128);
    }
 
    if (_has_bonus_enemy)
    {
        bonus_spawn_x = (-3 - global.wave) + (_count - 1) * 2;
        bonus_spawn_y = 100;
        alarm[0]      = round(bonus_spawn_delay * game_get_speed(gamespeed_fps));
    }
 
    global.enemies_remaining = _count; 
}
