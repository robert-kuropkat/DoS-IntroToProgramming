var _h = 0, _v = 0;
if (keyboard_check(vk_right)) _h =  1;
if (keyboard_check(vk_left)) _h  = -1;
if (keyboard_check(vk_up)) _v    =  1;
if (keyboard_check(vk_down)) _v  = -1;
 
x += _h * move_speed * (delta_time / 300000);
y -= _v * move_speed * (delta_time / 300000); 
x  = clamp(x, 0, x_boundary);
y  = clamp(y, 0, y_boundary);
 
var _moving = (_h != 0) || (_v != 0);
if (_moving)
{
    blink_time += delta_time / 1000000;
    visible     = (floor(blink_time * 6) mod 2 == 0);
    if (!audio_is_playing(snd_walking_beep)) audio_play_sound(snd_walking_beep, 10, true);
 
    if      (_h > 0) sprite_index = spr_player_right;
    else if (_h < 0) sprite_index = spr_player_left;
    else if (_v > 0) sprite_index = spr_player_up;
    else             sprite_index = spr_player_down;
}
else
{
    visible      = true;
    blink_time   = 0;
    audio_stop_sound(snd_walking_beep);
    sprite_index = spr_player_default;
}
 
fire_cooldown -= delta_time / 1000000;
if (  keyboard_check_pressed(vk_space)
   && global.game_active
   && global.step_count != global.start_step
   && fire_cooldown     <= 0
   )
{
    instance_create_layer(x, y - bullet_y_offset, "Instances", obj_bullet);
    fire_cooldown = fire_cooldown_max;
    audio_play_sound(snd_shoot, 10, false);
}
