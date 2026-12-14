if (!global.game_started)
{
    if (keyboard_check_pressed(vk_space))
    {
        global.game_started = true;
        global.game_active  = true;
        global.start_step   = global.step_count;

		audio_play_sound(snd_game_start, 10, false);
        with (obj_enemy_spawner) scr_spawn_enemies();
    }
    exit;
}
 
if (  !global.game_active 
   && keyboard_check_pressed(ord("R"))) scr_reset_game();

if (global.next_wave_requested)
{
    global.next_wave_requested = false;
    with (obj_enemy_spawner)
    {
        scr_clear_enemies(); 
        scr_spawn_enemies();
    }
    global.wave_message_time_left = 1;
}
 
if (global.wave_message_time_left > 0) global.wave_message_time_left -= delta_time / 1000000;
