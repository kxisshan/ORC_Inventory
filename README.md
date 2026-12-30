# ORC Inventory

Windows inventory application for connecting to the shared ORC laboratory
inventory.

## Quick start

1. Download [`ORC_Inventory.zip`](./ORC_Inventory.zip), or download the
   package folder.
2. Extract the ZIP to a normal local folder. Do not run the application from
   inside the ZIP or from a cloud-synchronized folder.
3. Open the extracted `ORC_Inventory` folder from the ZIP and double-click
   `start_inventory.bat` (or use the package launcher at
   [`start_inventory.bat`](./ORC_Inventory/ORC_Inventory/start_inventory.bat)
   when browsing the repository). The launcher downloads the current package into
   `C:\Users\Public\Documents\ORC_Inventory`, creates an **ORC Inventory**
   desktop shortcut, and starts the installed copy.
   The BAT can also be downloaded by itself; it downloads the installation
   helper from GitHub when the helper is not beside it. The ZIP is recommended
   because it includes all package files together.
   Edge may warn about a directly downloaded BAT because unsigned script files
   have no publisher reputation. Do not disable SmartScreen; use the ZIP or
   digitally sign the launcher for an organization-wide deployment.
4. On the first run, the launcher creates the Python environment and installs
   the required packages. Internet access is required during setup.
5. When the launcher is run later, it checks GitHub for a newer version.
   Press **Enter** to update or **Esc** to skip the update. The virtual
   environment and local application data are preserved. If GitHub is
   unavailable, the installed version starts normally.
6. When the browser opens, enter your name or choose an existing user.

## Shared inventory requirement

The computer must have access to the shared inventory folder:

```text
S:\61501_Users\Kabir\orc_lab_data
```

The shared data is not included in this repository. Ask IT or the inventory
administrator if the network share is unavailable.

## Desktop shortcut

After extracting the application, double-click
[`app/create_shortcut.bat`](./ORC_Inventory/ORC_Inventory/app/create_shortcut.bat)
to create a desktop shortcut with the ORC logo.

## Important notes

- Do not run `app\setup_shared.bat` on each computer. The shared inventory
  should already be initialized.
- Keep the launcher console window open while using the application.
- The normal launcher serves the application only on the local computer.
- The network launcher exposes the application without passwords and should
  only be used with IT approval.

For detailed backup and recovery instructions, see the
[application README](./ORC_Inventory/ORC_Inventory/README.md).