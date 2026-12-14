function scr_register_kill(points = 10)
{
    global.enemies_remaining     -= 1;
    obj_game_manager.__dnd_score += points; 
    if (global.enemies_remaining <= 0) scr_wave_cleared();
}
