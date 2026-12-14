draw_set_font   (fnt_hud);
draw_set_color  (c_yellow);
draw_set_halign (fa_left);
draw_text       (20, 20, "Score: " + string(obj_game_manager.__dnd_score));
draw_set_halign (fa_right);
draw_text       (display_get_gui_width() - 20, 20, "Lives: " + string(obj_game_manager.__dnd_lives));
draw_set_halign (fa_center);
draw_text       (display_get_gui_width() / 2, 20, "Wave: " + string(global.wave) + " of " + string(global.total_waves));
