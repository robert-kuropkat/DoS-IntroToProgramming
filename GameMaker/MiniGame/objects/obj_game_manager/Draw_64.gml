draw_set_font(fnt_banner);
draw_set_halign(fa_center);
draw_set_valign(fa_middle);

var _cx = display_get_gui_width() / 2;
var _cy = display_get_gui_height() / 2; 
 
if (!global.game_started)
{
    var _fade = clamp((current_time / 1000 - title_start_time) / 0.5, 0, 1);
    draw_set_color(c_yellow);
    draw_set_alpha(_fade);
    draw_text(_cx, _cy, "Kestrel Watch\nPress SPACE to begin your watch");
    draw_set_alpha(1);
    exit;
}
 
if (  global.has_won 
   || global.has_lost) draw_set_alpha(clamp((current_time / 1000 - win_lose_start_time) / 0.5, 0, 1));
else draw_set_alpha(1);
 
draw_set_color(c_yellow);
if (global.has_won)                    draw_text(_cx, _cy, "You Win! Press R to Restart");
if (global.has_lost)                   draw_text(_cx, _cy, "Game Over - Press R to Restart");
if (global.wave_message_time_left > 0) draw_text(_cx, _cy, "Wave " + string(global.wave) + "!");
draw_set_alpha(1);
