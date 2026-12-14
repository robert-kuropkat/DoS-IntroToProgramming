if (!global.game_active) exit;

time_until_next -= delta_time / 1000000;
if (time_until_next <= 0)
{
	instance_create_layer(800 + random_range(-300, 300), 50, "Instances", obj_power_up);
	time_until_next = random_range(min_interval, max_interval);
}