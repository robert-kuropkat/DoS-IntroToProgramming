if (broken)                exit; 
if (other.being_destroyed) exit; 
 
other.being_destroyed = true;
with (other) instance_destroy();
scr_register_kill(0); 
hits_remaining -= 1;
 
if (array_length(damage_colors) > 0)
{
    var _index  = clamp(array_length(damage_colors) - hits_remaining, 0, array_length(damage_colors) - 1);
    image_blend = damage_colors[_index];
}
 
if (hits_remaining <= 0)
{
    broken  = true;
    visible = false;
}
