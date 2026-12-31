# Lab Inventory

A small web app for the lab computer. It answers three questions: **where is it**, **who has it**, and **does it work**. It covers parts (lenses, mounts, fibers and so on, counted by quantity) and instruments (one entry per unit, with serial number, manuals, known issues and calibration dates).

The inventory from `Old` is the starting data for Kabir's database.

---

## 1. First start (Windows)

1. Make sure `S:\61501_Users\Kabir\orc_lab_data` is mapped and accessible with
   read and write permissions. All work laptops must use the same network
   share. This is not a OneDrive, SharePoint or Dropbox synchronized folder.
2. Copy this package to a writable local folder. Double-click
   `start_inventory.bat`. It downloads the current package from the public
   GitHub repository into `C:\Users\Public\Documents\ORC_Inventory`, creates
   an **ORC Inventory** desktop shortcut, and starts the installed copy.
   Internet access is needed for the initial download.
   When no installed copy exists, it asks whether to install. Press **Enter**
   to install or **Esc** to continue without installing.
   The BAT can also be downloaded by itself; in that case it first downloads
   its installation helper from GitHub. The ZIP is recommended because it
   includes the helper and all package files together.
   Edge may warn about a directly downloaded BAT because unsigned script files
   have no publisher reputation. Do not disable SmartScreen; use the ZIP or
   have the launcher digitally signed for an organization-wide deployment.
3. If Python 3.10 or newer is not available, the launcher downloads the
   official Python installer and installs it for the current Windows user,
   without requesting administrator rights. Your organization's software
   policies or Windows prerequisites may still require help from IT.
4. If this is the first deployment only, run `app\setup_shared.bat` once. It
   initializes the share from the included old-inventory snapshot and assigns
   it to Kabir. It refuses to overwrite an existing shared inventory. Do not
   run setup separately for every user.
5. Double-click **`start_inventory.bat`**. The first start installs flask,
   openpyxl and waitress in a local virtual environment. The browser opens at
   **http://127.0.0.1:5000**. Keep the black window open while using the app.
6. At **Enter your name**, choose an existing name from the dropdown or leave
   **Add new** selected and type a new name. The chooser is shown whenever the
   application is opened. Names are matched without case sensitivity, so
   `Alice`, `alice` and `ALICE` select the same user. The same **Add new**
   dropdown behavior is used for editable lists such as categories, locations,
   responsible people and wishlist requesters. Your changes go into your own
   database file, while the app shows the combined inventory. Refresh or
   reopen a page to see others' changes.

The app coordinates saves through a lock on the share. For conflicting edits,
the latest saved change wins. Earlier versions remain in the change journals,
and item edits appear in History. If the
share is unavailable, the app reports an error instead of using a local copy.
Only use the app to change its databases; do not edit or synchronize its files
with another program.

When started again, the launcher checks GitHub for a newer version. Press
**Enter** to update or **Esc** to skip the update. The installed virtual
environment, local secret key and local application data are preserved during
updates. If GitHub cannot be reached, the installed version starts normally.

There are **no passwords**: anyone who can access the share can select another
person's name or access its files. The organization must enforce access to the
shared folder. Test access from each work laptop before relying on the system.

**Logo shortcut:** Windows does not support a custom icon directly on a `.bat`
file. To create a desktop shortcut with the ORC logo, double-click
`app\create_shortcut.bat`. It does not replace an existing shortcut. If the
application folder is moved, remove or rename the old shortcut before creating
it again. You can also put a shortcut in the Windows startup folder
(`Win+R` → `shell:startup`).

---

## 2. Everyday use

| I want to… | Do this |
|---|---|
| **Find something** | Type in the big search box: part number, words from the name, a location, a person or a serial number. Several words narrow the search (`aspheric 2.7`). The filters below the box narrow it further: category, status, wavelength band, location, person. |
| **Take something** | Open the item, write where it is going ("2.3 µm setup"), then press **I'm taking it**. The item now shows who has it. |
| **Give it back** | Open the item and press **Returned**. The app reminds you of its location. |
| **Report a problem** | Open the item → **Edit** → set **Status** to *Known issue*, *Defective* or *Under repair*, and describe the problem under **Known issues**. Example: *"Wavelength reads +0.12 nm high around 2.0 µm (checked 2026-12-01)"*. The note appears in a coloured box on the item page and as ⚠ in the lists. |
| **Add a manual** | Open the instrument and go to **Manuals, instructions and files**. Upload a PDF, or paste a link to the manufacturer's page. |
| **Add a new purchase** | **+ Add part** or **+ Add instrument** in the top bar. For a second unit of an instrument you already have, open the first one and use **Copy as new**. |
| **Ask for something to be bought** | **Wishlist** → fill in the form at the bottom. When it arrives, press **Received**. A pre-filled form opens and puts it straight into the inventory. |
| **See who changed what** | **History** shows all changes. Each item also shows its own history. |

**Your name:** use **Change** at the top right to select another name while the
app is running. The chooser also appears automatically each time the
application is opened. There are no passwords.

### Status values
- **OK**: working and complete.
- **Known issue**: usable, but read the note first.
- **Defective**: do not use.
- **Under repair**: sent away or being fixed.
- **Missing**: could not be found.
- **Not verified**: from the old list, not checked yet.
- **Given away / lent out**: outside the group.

### Wavelength bands
The coloured dots match the stickers: **blue** 0.9 µm, **green** 2.0, **yellow** 2.3, **orange** 2.7, **red** 3.0, **white** broadband / uncoated.

For imported items, the bands were filled in automatically from the coating range in the description. For example, "AR 1.8–3 µm" gives 2.0, 2.3, 2.7 and 3.0. Please check them during verification.

### Low stock and calibration
- **Low stock:** give an item a **Low-stock minimum**, for example probe tips or wipes. It is flagged when the quantity drops to that number or below.
- **Calibration:** for instruments, fill in **Next calibration / check due**. The Search page counts what is due within 30 days, and the Instruments list shows those dates in orange (due soon) or red (overdue).

---

## 3. Verifying the old list (unpacking the boxes)

1. Go to **Verify**.
2. At the top, choose the box you are unpacking (**Moving box 01–35**) or the cabinet you are filling. Every row then uses that location automatically.
3. For each item you take out, check the number, then press **✓ Found**. If an item never turns up, press **✗ Not found**: it becomes *Missing* and you can change it later.
4. If you find something that is not on the list, use **+ Found something not on the list**.

When an item moves from its moving box into a cabinet, change its location with **Edit**.

Add your real storage places (for example *Cabinet 3 / Drawer 2*) under **Settings → Locations**. You can also add them directly from any location dropdown via **+ Add new…**. Once the boxes are empty, delete the "Moving box" entries in Settings.

---

## 4. Excel

- **Settings → Download everything as Excel**: a clean workbook with all items, who has what, the wishlist and the dropdown lists. It works as a report, or for anyone who prefers Excel.
- **Settings → Import new items from Excel**: add rows with an **empty ID** at the bottom of the downloaded Items sheet, then upload the file. Only new rows are added. **Changes to existing rows in Excel are not imported**, so the app always remains the master copy.

---

## 5. Backups and data

The shared folder contains `users` (one database per user), `uploads`,
`backups` and the coordination file `inventory.lock`. All of the user
databases and uploads are needed to reconstruct the combined inventory.
Deleted attachment files are retained so backups and earlier records are not
damaged; this uses additional storage.

At every application start, a complete ZIP backup of `users` and `uploads` is
created under `backups`. Run `app\backup_shared.bat` for an extra backup. Backups
are not automatically deleted; manage them according to your organization's
retention policy and keep copies in a separate approved location.

To restore, stop the app on **all** computers, preserve the current shared
folder elsewhere, and extract one complete backup's `users` and `uploads`
folders into the shared folder, replacing both together. Do not combine files
from different backups. Restart the app and check the inventory. Restore and
access permissions may require help from IT.

`app\data\inventory.db` in the package is only the original setup snapshot, not
the current shared inventory. Do not use it as a current backup. When moving
the app to another computer, copy the package without `app\.venv` or
`app\data\secret.key`; do not rerun setup if the share is already initialized.

---

## 6. Access from other computers

- Normally each user starts the app locally and connects to the same mapped
  network share. A separate firewall opening is not required for this mode.
- `app\start_inventory_network.bat` exposes the app to other computers and has no
  authentication. Do not use it without IT approval and suitable network
  access controls.

---

## Files

| File | What it is |
|---|---|
| `start_inventory.bat` | Start on this computer only |
| `tools\launcher.ps1` | Download, update and shortcut logic used by the launcher |
| `app\` | Application files, templates, logo, local runtime and setup snapshot |
| `app\create_shortcut.bat` | Create a desktop shortcut with the ORC logo |
| `app\setup_shared.bat`, `app\backup_shared.bat` | One-time setup and on-demand backup |
| `app\start_inventory_network.bat` | Start so that other computers on the network can open it too |

The legacy `import_old_excel.py` operates on the packaged local snapshot, not
the shared inventory. Do not rerun it as a migration or restore method.
