# JEOL image labeler

Labels JEOL microprobe images (BSE, SE, CL…) with the analysis points from a JEOL
data export, so each spot shows up on the image with its name and a scale bar.

**[Download jeol_labeler.py](https://github.com/stephencaver/jeol-labeler/raw/main/jeol_labeler.py)**
(right-click and choose *Save link as* / *Download Linked File* if it opens as text).
That one file is all you need; the rest of this repository is tests and notes for
developers. It works on Windows and Mac.

## Using it

Whichever computer you use, the labeler asks for the folder of images, then the Excel
export. The first run installs the packages it needs (pandas, matplotlib, openpyxl),
which takes a minute and needs the internet. Labeled images are saved in a
`labeled_images` folder inside the image folder, which opens when it's done, and the
window prints a summary of every image. Everything that went wrong (skipped images,
images with no points, points off their image, and every spreadsheet point that
matches no image, listed in full) is also saved as `problems.txt` in the
`labeled_images` folder, so you can keep it or work through it later. It's replaced on
every run.

### Windows

1. Install Python from [python.org](https://www.python.org/downloads/) if the computer
   doesn't have it. On a lab machine without admin rights, uncheck **Use admin
   privileges** and check **Add python.exe to PATH** in the installer.
2. Double-click **`jeol_labeler.py`** (or right-click, *Edit with IDLE*, and press F5).
3. Pick the folder of images, then the Excel export.

From PowerShell you can skip the pickers:

```powershell
py jeol_labeler.py "C:\path\to\images" "C:\path\to\data.xlsx"
```

### Mac

1. Install Python from [python.org](https://www.python.org/downloads/) (the *macOS
   64-bit universal2 installer*). It needs an administrator password once; on a
   managed lab Mac, ask whoever looks after it. Don't rely on the `python3` that
   comes with the Mac or with Homebrew: the first has an old version whose pickers
   can fail, and the second won't let the labeler install its packages.
2. If the download ended up named `jeol_labeler.py.txt`, rename it to
   `jeol_labeler.py`.
3. Right-click **`jeol_labeler.py`**, choose **Open With > IDLE**, then choose
   **Run > Run Module** (or press F5, which is fn+F5 on most Mac keyboards).
4. Pick the folder of images, then the Excel export. On a Mac the picker shows what
   to choose at the top of the window instead of in its title bar.
5. If the Mac asks whether Python may access files in Documents, Desktop, Downloads
   or Dropbox, click **Allow**.

Double-clicking a `.py` file on a Mac opens it as text rather than running it. To run
it with a double-click instead, right-click it, choose **Get Info**, set **Open with**
to **Python Launcher** (installed with Python), and click **Change All...**. It then
runs in a Terminal window.

From Terminal you can skip the pickers. Type `python3 jeol_labeler.py ` with a space at
the end, then drag the folder and the Excel file from Finder into the window to fill in
their paths:

```bash
cd ~/Downloads
python3 jeol_labeler.py "/Users/me/Dropbox/probe/images" "/Users/me/Dropbox/probe/data.xlsx"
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

At the top of `jeol_labeler.py`. Edit it in IDLE (right-click, *Edit with IDLE* on
Windows, *Open With > IDLE* on Mac) or Notepad. Avoid TextEdit on a Mac: it can turn
the `"` quotes into curly ones, which Python won't read.

| Setting | Default | |
|---|---|---|
| `SAVE_AS` | `"png"` | `"png"`, `"pdf"` or `"tif"`; join with `&` to save several at once, e.g. `"png&pdf"` |
| `SHORT_LABELS` | `True` | `grt108` instead of the full SAMPLE name |
| `LABEL_FONT_SIZE` | `5` | points |
| `SHOW_LABEL_BOXES` | `False` | white box behind labels |
| `LABEL_OUTLINE` | `False` | thin white outline, for labels over dark grains |
| `AVOID_OVERLAP` | `True` | crowded points get labels in an ordered row with leader lines |
| `SAVE_PROBLEM_LIST` | `True` | save `labeled_images/problems.txt` listing the problems found |
| `IMAGE_EXTENSIONS` | tif, tiff, bmp, png, jpg, jpeg | the first listed wins if an image exists in two formats |

Colors, point size and the rest are in `ImageAnnotatorConfig`.

## Troubleshooting

| Summary says | Meaning |
|---|---|
| `no matching points` | No SAMPLE name contains this image's name. Expected for overview/macro images. |
| `N outside the image` | The point names this image but its stage position is off the image: wrong image, or a typo in X/Y. |
| `SKIPPED: no X.txt next to the image` | The JEOL metadata file is missing or named differently. |
| `can't save … Is it open in another program` | Close the earlier output (or wait for Dropbox) and run again. |
| `didn't match any image name` | Points in the spreadsheet with no image in the folder. |
| `Couldn't install pandas, …` | The first-run install failed. Check the internet connection and run again; the message gives the command to install them by hand. |
| `The file pickers need Python from python.org` | Mac only: this Python can't show pickers. Paste or drag in the paths, or install Python from python.org. |

Files whose names start with `.` (such as the `._BSE19.tif` copies a Mac leaves on USB
sticks) are ignored.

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
- The scale bar keeps clear of the points and labels: it goes in the bottom-left
  corner if that's clear, otherwise another clear corner, otherwise a clear spot
  along the bottom or top edge. Images where nothing is clear are listed in
  `problems.txt`. Set `SCALE_BAR_CORNER` at the top of the file to always use one
  corner instead.

## Development

```powershell
py -m pip install -r requirements-dev.txt     # Mac: python3 -m pip ...
py -m pytest                                  # Mac: python3 -m pytest
```

GitHub Actions runs the tests on Windows and macOS with Python 3.14 for every pull
request. Nothing in the tests opens a window, so the pickers and opening the output
folder are only checked by hand.

The tests generate their own fake images and spreadsheets; no lab data is needed or
stored in the repository. The version number and history are at the top of
`jeol_labeler.py`.
