# JEOL image labeler

Single-file Python tool (`jeol_labeler.py`) used in a geology lab to label JEOL
electron-microprobe images with analysis points from a JEOL Excel export. The users
run it by double-clicking on a Windows lab machine (Python 3.14 from python.org, no
admin rights, data in Dropbox). They are not programmers: everything they need is
in the pickers, the printed summary and the settings block at the top of the file.

## Layout

- `jeol_labeler.py`: the tool. Keep it a single self-contained file; users copy
  it around by itself.
- `convert_bmp_to_tif.py`: standalone helper.
- The original script it was rewritten from is only in git history (commit `6f2722b`,
  `original/`); README "Changes from the original script" lists what was fixed.
- `tests/test_labeler.py`: pytest suite that builds fake JEOL images, `.txt`
  metadata and Excel exports in `tmp_path`.

## How it works

- `load_data` reads every sheet with `header=None`, finds the row containing
  SAMPLE / X-POS / Y-POS (column names are compared lowercased with non-alphanumerics
  removed) in the first 100 rows, and drops rows without a sample name or numeric
  coordinates.
- Each image `NAME.ext` needs `NAME.txt` with `$CM_FULL_SIZE`, `$CM_STAGE_POS`,
  `$$SM_MICRON_BAR` (pixels) and `$$SM_MICRON_MARKER` (microns). Images taller than
  `$CM_FULL_SIZE` are cropped to remove the JEOL data bar.
- A point belongs to an image when SAMPLE contains `re.escape(NAME) + "[-_.]"`.
  Stage X/Y are in mm: pixel = centre + 1000 * (stage - pos) * px_per_micron, with
  y inverted. Points off the image are counted, not drawn.
- Lettered images (`BSE9a`, `BSE9b`) also try points naming `BSE9` when there is no
  `BSE9` image (`parent_name`, `borrow_from`).
- `callout_layout` decides label placement in image pixels: plain label up-right of
  the point unless it would overlap another label or point; overlapping groups get
  ordered rows with elbow leader lines (split above/below when there's room).
- The scale bar is `bar_pixels` long. The original script drew it
  `pixels * pixels / microns` long; don't reintroduce that.

## Conventions

- Bump `__version__` and the "Version x.y.z" line, and add a VERSION HISTORY entry at
  the top of `jeol_labeler.py`, for every user-visible change. Users report
  problems with screenshots that show the version on the first line.
- Messages printed for users should say what happened and what to do, in plain
  words. One bad image must never stop the batch.
- Real data uses names like `Un   53  GC-2C_BSE19_grt108` (SAMPLE) and `BSE19.tif`,
  `17WM4_ROI-7_Macro.tif`, `BSE_GC-1A_Big1.bmp` (images).
- Don't commit lab data (images, spreadsheets); `.gitignore` excludes them.
- Run `py -m pytest` (or `python3 -m pytest`) before committing. When changing label
  layout, also render a PNG and look at it: tests check positions, not appearance.
