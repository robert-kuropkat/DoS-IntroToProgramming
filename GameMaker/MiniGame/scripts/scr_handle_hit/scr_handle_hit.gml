function scr_handle_hit()
{
    instance_create_layer(x, y, "Instances", obj_explosion);
    sprite_index = spr_enemy_white;
    alarm[1]     = round(0.03 * game_get_speed(gamespeed_fps));
    alarm[2]     = round(0.06 * game_get_speed(gamespeed_fps));
    alarm[3]     = round(0.10 * game_get_speed(gamespeed_fps));
}
