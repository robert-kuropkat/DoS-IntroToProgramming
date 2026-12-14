if (other.being_destroyed) exit;
 
other.being_destroyed = true;
audio_play_sound  (snd_hit, 10, false);
scr_register_kill (other.point_value);

with (other) scr_handle_hit();
instance_destroy();
