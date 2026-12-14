global.step_count             =  0;
global.enemies_remaining      =  5;
global.has_won                =  false;
global.has_lost               =  false;
global.game_active            =  false;
global.game_started           =  false;
global.wave                   =  1;
global.total_waves            =  3;
global.next_wave_requested    =  false;
global.wave_message_time_left =  0;
global.start_step             = -1; 
__dnd_lives                   =  3;
__dnd_score                   =  0;
win_lose_start_time           = -1;
title_start_time              =  current_time / 1000; 

camera_set_view_size (view_camera[0], 1600, 900);
camera_set_view_pos  (view_camera[0], 0, 0);
 