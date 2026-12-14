var _inst          = instance_create_layer(bonus_spawn_x, bonus_spawn_y, "Instances", obj_enemy);
_inst.point_value  = 50;
_inst.is_bonus     = true; 
_inst.sprite_index = spr_enemy_white;
_inst.image_blend  = make_color_rgb(255, 217, 51);
_inst.speed_y      = 1.5 + (global.wave - 1) * 0.5;