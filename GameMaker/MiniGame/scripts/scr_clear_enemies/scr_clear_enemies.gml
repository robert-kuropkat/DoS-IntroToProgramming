function scr_clear_enemies()
{
    alarm[0] = -1; 
    with (obj_enemy) instance_destroy();
}
