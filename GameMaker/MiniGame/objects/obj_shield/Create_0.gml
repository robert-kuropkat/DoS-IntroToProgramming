hits_remaining = 3;
damage_colors  = [make_color_rgb(230, 230, 100), make_color_rgb(230, 140, 80)]; // one entry per hit taken, brightest/least-damaged first - size this array to hits_remaining - 1
starting_hits  = hits_remaining;
starting_blend = image_blend;
broken         = false;
