# Tools-vbscript

Personal collection of VBScript utilities for Windows: bulk file renaming,
differential copy/scan by extension, hardware inventory through WMI, and drive
customization (icon + volume label). All the scripts date from the period of
learning CMD/VBS, from 2012 to date.

## Requirements

- Windows with Windows Script Host (installed by default).
- Run them by double-clicking (uses `wscript.exe`, with dialog windows), or
  from a console with `cscript name.vbs` (just as interactive, but with
  output in the same console instead of separate windows).

## Scripts

Each script has, at the top of the file, a header with the full detail:
what it asks for, in what order, and what effects it has on disk. Here is just
a one-line index per script — for the detail, open the file.

| Script | What it does |
|---|---|
| `CambiarCoincidenciaOprefijo.vbs` | Renames in bulk the files of a folder and its subfolders: adds a prefix, or searches and replaces text in the name. |
| `CambiarIcono.vbs` | Prepares an `autorun.inf` with a rotating icon and volume label for the current drive (meant for USB). |
| `ChangeExt.vbs` | Changes the extension of the files matching a given extension, recursively. |
| `CopyScanFiles.vbs` | Scans or makes a differential copy of files by extension, in one folder or across the whole system. |
| `CSFAviJpg.vbs` | Variant of `CopyScanFiles.vbs` with no questions: always copies `.mp4`/`.jpg` from all drives. |
| `InventarioPC.vbs` | Gathers the machine's hardware/software data through WMI, shows it and saves it to `Info<Machine>.xls` (tab-separated text). |
| `RenamerList/CutNum.vbs` | Prepares `Lista.inf` from `Lista2.inf`, trimming characters from the start of each line. |
| `RenamerList/RenamerDinamico.vbs` | Generates a bulk-rename `.bat` (`ExeRen.bat`) from `Lista.inf`, for files already renamed to a common base name in Explorer. |

`Iconos/` has the `.ico` files and `Contador.txt` (turn of the rotating icon) used by `CambiarIcono.vbs`.

## Before using any of these

Most of them do **irreversible** operations on files (rename, move,
overwrite) and do not ask for confirmation with a preview. Try them first
on a copy of the files, not on the original.

## Tests

There is a regression test suite in `tests/` (there is no test framework
for VBScript, so it is built with `cscript` + PowerShell). See
[`tests/README.md`](tests/README.md) for how to run it and how it works.

```powershell
powershell -File tests\run-tests.ps1
```
