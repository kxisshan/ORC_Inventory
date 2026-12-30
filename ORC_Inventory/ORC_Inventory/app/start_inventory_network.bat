@echo off
rem Same as start_inventory.bat, but other computers on the network can open the app too.
rem Ask IT first: Windows Firewall must allow port 5000, and there is no password in the app.
call "%~dp0..\start_inventory.bat" --lan
