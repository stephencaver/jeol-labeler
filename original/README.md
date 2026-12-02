# Original script

`jeol_labeler_CSUformat.py` is the script `jeol_labeler_easy.py` was rewritten from,
kept unchanged for reference. `run_labeler.py` is an early runner for it.

Known issues in the original, fixed in the easy version: the scale bar is drawn
`pixels * pixels / microns` long instead of `pixels`; the header row must be row 1;
column names must be exactly `X_POS` / `Y_POS`; one bad image stops the batch.
