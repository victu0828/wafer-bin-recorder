# Wafer Bin Recorder

**English** | [繁體中文](README.zh-TW.md)

A small desktop tool for recording the bin of each die on a wafer by hand. It turns the records into a table of which dies fell into each bin, and compares two measurements of the same wafer (for example before and after a retest) to show how the bins changed.

- Needs only Python 3.7 or later with the built-in tkinter; no packages to install
- The current version and what changed in each release: see [CHANGELOG.md](CHANGELOG.md)
- The full user guide: see [README.txt](README.txt) (in Traditional Chinese, like the interface)

## Running

On Windows, double-click `run_bin_recorder.bat`. It finds a usable Python by itself, looking first for a portable Python in the program folder and then for one installed on the PC. You can also run it directly:

```
python bin_recorder.py
```

## Files

| File | Purpose |
| --- | --- |
| `bin_recorder.py` | The program |
| `run_bin_recorder.bat` | Windows launcher |
| `README.txt` | User guide (Traditional Chinese) |
| `CHANGELOG.md` | Changes in each version |
| `release.py` | Release helper: updates the version number, writes the changelog, commits and tags |
| `LICENSE` | License (MIT) |

The record file `bin_records.json`, personal settings, exported CSV and Excel files and any portable Python folder are listed in `.gitignore` and never go into version control.

## Version numbers

Versions are written `vMAJOR.MINOR`, for example `v5`, `v5.1`, `v6`:

- Fixes and small adjustments: increase the minor number (`v5` → `v5.1` → `v5.2`)
- New features or a change in the data format: increase the major number (`v5.x` → `v6`)

Each version has a git tag of the same name, and the program's window title shows the same version number (`APP_VERSION` in `bin_recorder.py`).

## Releasing a new version

After changing and testing the program, run this in the repository folder:

```
python release.py v5.1 "Fix an error when importing CSV" "Add sorting to the comparison tab"
git push origin main --tags
```

`release.py` does the following:

1. Updates the version number in `bin_recorder.py`, `README.txt` and `run_bin_recorder.bat`
2. Adds a section for the new version at the top of `CHANGELOG.md` (each quoted argument becomes one item)
3. Commits all changes with the message "version: first item"
4. Creates a tag of the same name

Add `--dry-run` to see what it would do without changing anything.

## Looking at older versions

```
git tag                      list all versions
git checkout v4.1            switch to the files of v4.1
git checkout main            return to the latest version
git diff v4.1 v5 --stat      see which files changed between two versions
```

## License

This project is licensed under the [MIT License](LICENSE).

---

Developed with AI assistance.
