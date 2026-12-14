function scr_register_escape()
{
    obj_game_manager.__dnd_lives -= 1;
    global.enemies_remaining     -= 1;
    if (obj_game_manager.__dnd_lives <= 0)
    {
        with (obj_game_manager) win_lose_start_time = current_time / 1000;
        global.has_lost    = true;
        global.game_active = false;
        audio_play_sound(snd_game_over, 10, false);
    }
    else if (global.enemies_remaining <= 0)
         { scr_wave_cleared(); }
    else { audio_play_sound(snd_life_lost, 10, false); }
}
