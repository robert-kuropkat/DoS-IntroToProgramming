y -= move_speed * (delta_time / 10000);
if (y < -6) instance_destroy();
 
if (flash_timer > 0)
{
    flash_timer -= delta_time / 10000;
    if (flash_timer <= 0)
    {
        image_blend   = c_white;
        image_xscale /= 1.3;
        image_yscale /= 1.3;
    }
}
