# ORC Inventory

This package connects a Windows PC to the existing shared inventory. It does
not include the inventory database, uploaded files, local secret key or Python
virtual environment.

## Set up another PC

1. Make sure the existing network share is mapped as
   `S:\61501_Users\Kabir\orc_lab_data` and that you have read and write
   access. Ask your IT team if the share is unavailable.
2. Extract the complete ZIP to a writable local folder. Do not run the app
   from inside the ZIP or from a cloud-synchronized folder.
3. Double-click `start_inventory.bat`. If Python 3.10 or newer is missing, it
   downloads the official installer and installs Python for the current Windows
   user without requesting administrator rights. It then creates a local
   virtual environment and installs Flask, openpyxl and waitress. Internet
   access is required on the first run. Organization policies or Windows
   prerequisites may still require help from IT. Keep the console window open
   while using the app.
4. In the browser, enter your name or choose an existing one. The app combines
   the shared users' records. Refresh the page to see changes by other users.

Do not run `app\setup_shared.bat` on each PC. The shared inventory must already
be initialized; this package deliberately does not include its original setup
snapshot. If the inventory is missing, ask the inventory administrator to
restore the shared data from a complete backup.

## Logo shortcut

Double-click `app\create_shortcut.bat` to create a desktop shortcut with the
ORC logo. It will not overwrite an existing shortcut. If the application
folder is moved, remove or rename the old shortcut before recreating it.

## Shared data and backups

The shared folder contains all user databases, uploads and backups. Changes
are saved in the selected user's database. When edits conflict, the latest
saved change wins; earlier item edits appear in History.

An application name is not a password. Anyone with access to the share can
choose another name or access its files. Your organization must control access
to the shared folder.

A complete ZIP backup of user databases and uploads is created in the shared
folder's `backups` directory each time the app starts. Use
`app\backup_shared.bat` for an additional backup. Backups are not automatically
deleted. To restore, stop the app on all computers, preserve the current shared
folder, then restore `users` and `uploads` together from the same complete
backup. Consult IT if necessary.

The normal launcher serves the app only on the local PC.
`app\start_inventory_network.bat` exposes it to the network without passwords;
do not use that mode without IT approval and suitable access controls.
