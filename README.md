# JEOL image labeler

Labels JEOL microprobe images (BSE, SE, CL…) with the analysis points from a JEOL
data export, so each spot shows up on the image with its name and a scale bar.

**[Download jeol_labeler.py](https://github.com/stephencaver/jeol-labeler/raw/main/jeol_labeler.py)**
(right-click and choose *Save link as* if it opens as text). That one file is all you
need; the rest of this repository is tests and notes for developers.

## Using it

1. Install Python from [python.org](https://www.python.org/downloads/) if the computer
   doesn't have it. On a lab machine without admin rights, uncheck **Use admin
   privileges** and check **Add python.exe to PATH** in the installer.
2. Double-click **`jeol_labeler.py`** (or open it in IDLE and press F5).
3. Pick the folder of images, then the Excel export.

The first run installs the packages it needs (pandas, matplotlib, openpyxl). Labeled
images are saved in a `labeled_images` folder inside the image folder, and the window
prints a summary of every image.

From PowerShell you can skip the pickers:

```powershell
py jeol_labeler.py "C:\path\to\images" "C:\path\to\data.xlsx"
```

## What it expects

**Image folder:** each image (`.tif`, `.tiff`, `.bmp`, `.png`, `.jpg`) next to the
`.txt` file the JEOL writes with it, with the same name, for example `BSE19.tif` and
`BSE19.txt`. The `.txt` file supplies the stage position and scale.

**Excel file:** a sheet with `SAMPLE`, `X-POS` and `Y-POS` columns. The header row
doesn't have to be row 1 (JEOL exports start with the `.MDB` path), and `X_POS`,
`x pos` etc. also work.

**Matching points to images:** a point goes on an image when its SAMPLE name
contains the image name followed by `_`, `-` or `.`:

| SAMPLE | Image | Label shown |
|---|---|---|
| `Un 53 GC-2C_BSE19_grt108` | `GC-2C_BSE19.tif` or `BSE19.tif` | `grt108` |
| `Un 29 17WM4_BSE9_grt43` | `BSE9a.tif` / `BSE9b.tif` (no `BSE9.tif`) | `grt43`, on whichever image contains it |

Matching ignores whatever comes before the image name, so if two samples in one
spreadsheet both have a `BSE12`, name the images with the full prefix
(`WM24-05A_BSE12.tif`).

## Settings

At the top of `jeol_labeler.py`:

| Setting | Default | |
|---|---|---|
| `SAVE_AS` | `"pdf"` | `"pdf"`, `"png"`, `"tif"` or `"pdf&tif"` |
| `SHORT_LABELS` | `True` | `grt108` instead of the full SAMPLE name |
| `LABEL_FONT_SIZE` | `5` | points |
| `SHOW_LABEL_BOXES` | `False` | white box behind labels |
| `LABEL_OUTLINE` | `False` | thin white outline, for labels over dark grains |
| `AVOID_OVERLAP` | `True` | crowded points get labels in an ordered row with leader lines |
| `IMAGE_EXTENSIONS` | tif, tiff, bmp, png, jpg, jpeg | the first listed wins if an image exists in two formats |

Colors, point size and the rest are in `ImageAnnotatorConfig`.

## Troubleshooting

| Summary says | Meaning |
|---|---|
| `no matching points` | No SAMPLE name contains this image's name. Expected for overview/macro images. |
| `N outside the image` | The point names this image but its stage position is off the image: wrong image, or a typo in X/Y. |
| `SKIPPED: no X.txt next to the image` | The JEOL metadata file is missing or named differently. |
| `can't save … Is it open in a PDF viewer` | Close the earlier output (or wait for Dropbox) and run again. |
| `didn't match any image name` | Points in the spreadsheet with no image in the folder. |

## Other files

- `convert_bmp_to_tif.py`: converts every `.bmp` in a folder to a lossless `.tif`
  next to it. Not needed for labeling; the labeler reads `.bmp` directly.
- The original lab script this was rewritten from (`jeol_labeler_CSUformat.py`) is
  in the [first commit](https://github.com/stephencaver/jeol-labeler/tree/6f2722b/original).
  Until version 1.7.1 the labeler was called `jeol_labeler_easy.py`.

## Changes from the original script

- Scale bar length fixed. The original drew it `pixels * pixels / microns` long
  instead of `pixels` long, so it was the wrong length whenever the bar wasn't exactly
  1 pixel per micron. Point positions were not affected.
- The Excel file is read once instead of once per image, and the header row doesn't
  have to be row 1.
- One bad image (missing `.txt`, missing metadata) is reported and skipped instead of
  stopping the whole batch.
- Blank, numeric or mixed SAMPLE values no longer crash it.
- Image names containing extra dots or regex characters, e.g. `Grain.A(2).tif`, match
  their `.txt` file and samples correctly.
- Column names match regardless of capitalisation, spaces, hyphens or underscores, so
  `X_POS`, `X-POS` and `x pos` all work.
- The scale bar moves up if the default position would be off the image.

## Development

```powershell
py -m pip install -r requirements-dev.txt
py -m pytest
```

The tests generate their own fake images and spreadsheets; no lab data is needed or
stored in the repository. The version number and history are at the top of
`jeol_labeler.py`.
