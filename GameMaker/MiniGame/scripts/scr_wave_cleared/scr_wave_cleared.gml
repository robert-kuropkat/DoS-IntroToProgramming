function scr_wave_cleared()
{
    if (global.wave >= global.total_waves)
    {
        with (obj_game_manager) win_lose_start_time = current_time / 1000;
        global.has_won     = true;
        global.game_active = false;
        audio_play_sound(snd_win, 10, false);
    }
    else
    {
        global.wave               += 1;
        global.enemies_remaining   = 4 + global.wave;
        global.next_wave_requested = true;
        audio_play_sound(snd_wave_clear, 10, false);
    }
}
