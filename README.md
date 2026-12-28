# test-docx-sticker

Print a list of names onto a 3 × 4 sticker sheet. Reads a plain text file and writes a print-ready `.docx`.

## Features

- One name per line in, one sticker per name out (12 per page, extra pages added automatically)
- Auto-fits the font size to each sticker; long names wrap onto two lines
- Manual line breaks with `|` (e.g. `Rizky Ramadhan | Kelas 5A`)
- Resume a partly used sheet with `--start`
- Repeat each name with `--copies`
- Calibration page to check alignment before using real stickers
- Zero layout work in Word: exact row heights, fixed column widths, no cell padding

## Requirements

- [uv](https://docs.astral.sh/uv/getting-started/installation/)
- Python 3.13+ (uv downloads it if it is missing)

Dependencies ([python-docx](https://pypi.org/project/python-docx/) and [Pillow](https://pypi.org/project/pillow/)) are declared in `pyproject.toml` and pinned in `uv.lock`. Install them with:

```
uv sync
```

This step is optional: `uv run` creates the environment and installs the dependencies on first use.

## Quick start

1. Create `names.txt`:

   ```
   # lines starting with '#' and blank lines are ignored
   Ahmad Fauzi
   Siti Nurhaliza
   Rizky Ramadhan | Kelas 5A
   Muhammad Abdurrahman Al-Faruq
   ```

2. **Calibrate first** (see below), then generate:

   ```
   uv run main.py names.txt
   ```

   Output: `names_stickers.docx` next to the input file. Open it in Word and print.

## Calibration (do this once)

The default sticker dimensions are estimates. To verify them:

```
uv run main.py --calibrate -o calibration.docx
```

Print the result on plain paper, lay it over a real sticker sheet and hold both up to the light. If the outlines don't match the stickers, measure your sheet with a ruler and adjust the geometry (see [Sheet geometry](#sheet-geometry)). Once it lines up, you never need to repeat this.

## Options

| Option             | Default                 | Description                                                                                     |
| ------------------ | ----------------------- | ----------------------------------------------------------------------------------------------- |
| `input`            | –                       | Text file with one name per line                                                                |
| `-o`, `--output`   | `<input>_stickers.docx` | Output file                                                                                     |
| `--start N`        | `1`                     | First sticker to use on page 1 (1–12, left-to-right, top-to-bottom). Use for partly used sheets |
| `--copies N`       | `1`                     | Print each name N times                                                                         |
| `--upper`          | off                     | Uppercase all names                                                                             |
| `--font NAME`      | `Arial`                 | Font used in the docx                                                                           |
| `--font-file PATH` | auto                    | TTF file used only to measure text width                                                        |
| `--no-bold`        | off                     | Disable bold                                                                                    |
| `--max-size PT`    | `24`                    | Largest font size                                                                               |
| `--min-size PT`    | `8`                     | Warn when a name needs a smaller size than this                                                 |
| `--page`           | `sheet`                 | Docx page size: `sheet`, `a4`, `a5`, `letter`                                                   |
| `--offset-x CM`    | `0`                     | Shift the grid right (negative = left)                                                          |
| `--offset-y CM`    | `0`                     | Shift the grid down (negative = up)                                                             |
| `--grid`           | off                     | Draw sticker outlines (for alignment tests)                                                     |
| `--calibrate`      | off                     | Generate the outlined, numbered test page                                                       |

Examples:

```
# sheet already has 4 stickers used, 3 copies of each name, uppercase
uv run main.py names.txt --start 5 --copies 3 --upper

# printer won't accept a custom paper size: use A5 and nudge after a test print
uv run main.py names.txt --page a5 --offset-x 0.3 --offset-y 0.1
```

## Sheet geometry

All values are in centimetres. Defaults live in the `SHEET` dictionary at the top of `main.py`, and each can be overridden on the command line (underscores become hyphens).

| Setting                      | Default     | Meaning                                                     |
| ---------------------------- | ----------- | ----------------------------------------------------------- |
| `cols` / `rows`              | 3 / 4       | Stickers per row / column                                   |
| `label_w` / `label_h`        | 6.2 / 3.1   | Size of one sticker                                         |
| `gap_x` / `gap_y`            | 0.25 / 0.25 | Space between stickers                                      |
| `margin_left` / `margin_top` | 0.4 / 0.2   | Sheet edge to the first sticker                             |
| `sheet_w` / `sheet_h`        | 20.0 / 13.6 | Whole backing sheet (used as page size with `--page sheet`) |

```
uv run main.py names.txt --label-w 6.3 --label-h 3.0 --gap-x 0.2
```

## Printing tips

- **Paper size:** with `--page sheet` the document matches the sheet exactly, so create a matching custom paper size in your printer settings. If the printer refuses custom sizes, use `--page a5` or `--page a4` and adjust with `--offset-x` / `--offset-y`.
- **Margin warning:** Word may warn that margins are outside the printable area. Choose _Ignore_; text is kept 2 mm inside each sticker, so nothing important is clipped.
- **Print at 100% scale.** Turn off "fit to page" / "shrink to fit".
- **Test on plain paper first**, then on the real sheet.
- **Feed direction:** the sheet is landscape in the document. If your printer feeds it the other way round, the grid will be rotated; change the orientation or feed method in the printer dialog.

## How font fitting works

For each name the script measures text width (Arial or a metric-compatible font such as Liberation Sans) and picks the largest size, up to `--max-size`, that fits within the sticker minus a 2 mm padding. A two-line layout is used only when it allows a font at least 25% larger than a single line. Sizes are rounded down to half-points. Names that would need less than `--min-size` print a warning.

Without a TrueType font, a rough per-character estimate is used and a note is printed; results are still usable but may be slightly off.

## Troubleshooting

| Problem | Fix |
| --- | --- |
| Text is off-centre or crosses sticker edges | Re-check measurements with `--calibrate`; nudge with `--offset-x/y` |
| An extra blank page appears | The grid doesn't fit the page height; the script prints a warning. Reduce `--offset-y` or use a taller `--page` |
| A name is tiny | Shorten it, or split it with a `\|` so each line gets more room |
| Font looks different from Arial | The font isn't installed on the machine opening the docx; pass `--font` with an installed one |
| `import docx` fails or behaves oddly | Make sure the old `docx` package isn't installed (it conflicts with `python-docx`), then run `uv sync --reinstall-package python-docx` |

## Updating dependencies

```
uv lock --upgrade
uv sync
```

## Project layout

```
main.py            the program (single file)
pyproject.toml     project metadata and dependencies
uv.lock            pinned dependency versions
calibration.docx   sample calibration page
```

`names.txt` and `names_stickers.docx` are git-ignored, so create your own `names.txt` as shown in [Quick start](#quick-start).
