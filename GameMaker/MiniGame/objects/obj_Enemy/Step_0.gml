if (!global.game_active)         exit;
if (scr_formation_mode_active()) exit; 
 
y += speed_y * (delta_time / 10000);
if (y > obj_player.y_boundary)
{
    scr_register_escape();
    instance_destroy();
}
