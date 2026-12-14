function scr_reset_game()
{
    with (obj_enemy_spawner)        scr_clear_enemies();
    with (obj_shield)               scr_reset_shield();
    with (obj_formation_controller) scr_reset_formation();
 
    obj_game_manager.__dnd_score  = 0; 
    obj_game_manager.__dnd_lives  = 3;
    global.wave                   = 1;
    global.enemies_remaining      = 4 + global.wave;
    global.wave_message_time_left = 0;
    global.has_won                = false;
    global.has_lost               = false;
    global.next_wave_requested    = false;
    global.game_active            = true;
    global.start_step             = global.step_count;
 
    with (obj_game_manager)
    {
        win_lose_start_time = -1;
        title_start_time    = -1;
    }
 
    with (obj_enemy_spawner) scr_spawn_enemies();
}
