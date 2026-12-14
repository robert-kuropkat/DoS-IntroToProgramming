function scr_activate_rapid_fire(duration)
{
    rapid_fire_original = fire_cooldown_max;
    fire_cooldown_max   = 0.05;
    alarm[0]            = round(duration * game_get_speed(gamespeed_fps));
}
