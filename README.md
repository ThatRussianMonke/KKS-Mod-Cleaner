# KKS Mod Cleaner

Finds mods in `mods\MyMods` that none of your saved cards use, shows how much disk space removing them will free, and deletes them only if you confirm.
Works with **Koikatsu** and **Koikatsu Sunshine**.

**Languages:** English, Español, Русский, 日本語, 中文, 한국어

## Download
Grab the zip from [Releases](../../releases/latest), unzip it anywhere and run `Run KKS Mod Cleaner.bat` with the game closed.

## How to use
1. Unzip anywhere. If you put the folder inside your game folder (next to `mods` and `UserData`), it finds the game on its own; otherwise it asks you to pick the game folder.
2. Close the game.
3. Run `Run KKS Mod Cleaner.bat` and pick a language (Enter = your system language).
4. Every question lists what each key does. Read the list and the **TOTAL** line (how much space the cleanup frees), then choose:
   - `A` - delete all unused mods
   - `N` - delete only the numbers you type (for example `1,4,7-10`)
   - `Q` - do nothing

   Every deletion needs an extra `Y`; any other key cancels.

## What it checks
- Character cards (`UserData\chara`), coordinates (`UserData\coordinate`) and Studio scenes (`UserData\Studio\scene`), including subfolders.
- A mod counts as used if any card references its GUID, or (for MaterialEditor shader packs) one of its shader names.
- A second, strict pass searches every candidate GUID anywhere inside every card. Anything found there is listed as "disputed" and is never deleted.

## Duplicates
If the same mod is in several files, you choose: `K`/Enter keeps them all, `D` lets you pick which file to delete in each group (the newest one is marked). At least one file of every mod always stays.

## Safety
- Only `mods\MyMods` is touched. The repack's own mod folders are never touched.
- Files without a manifest are only listed, never deleted.
- Deletion is permanent (no Recycle Bin). Before deleting, a list of the removed mods is saved as `MyMods_deleted_<date>.txt` in the game folder, so you can re-download them.
- A mod you keep "for later" but have not used on any saved card yet will show up as unused. Check the list before you confirm.

## Command line
```
powershell -ExecutionPolicy Bypass -File CleanMyMods.ps1 [-GameDir "D:\Koikatsu Sunshine"] [-Lang en|es|ru|ja|zh|ko] [-DryRun]
```
`-DryRun` only shows the list and the total, nothing is deleted.

If Japanese, Chinese or Korean text shows as boxes or `?`, run it in Windows Terminal or set a CJK font (e.g. MS Gothic) in the console window properties.

## License
[MIT](LICENSE)