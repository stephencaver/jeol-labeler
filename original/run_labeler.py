"""
Runs jeol_labeler_CSUformat.py on a folder of JEOL images.

1. Put this file in the same folder as jeol_labeler_CSUformat.py
2. Edit the settings below
3. In PowerShell, from that folder:   py run_labeler.py
   (or open this file in IDLE and press F5)
"""
import os
import sys

from jeol_labeler_CSUformat import process_images, ImageAnnotatorConfig

# ------------------ EDIT THESE ------------------
# Keep the r in front of each path; it lets Windows backslashes work.

IMAGE_FOLDER = r"C:\Users\GeoData\Desktop\images"   # .tif images AND their matching .txt files
DATA_FOLDER = r"C:\Users\GeoData\Desktop\data"      # folder holding the Excel file
DATA_FILE = "probe_data.xlsx"                       # Excel file name
SHEET_NAME = 0                                      # 0 = first sheet, or the sheet name in quotes
IMAGE_EXTENSIONS = [".tif", ".tiff", ".jpg", ".png", ".bmp"]  # any of these; capitals don't matter
SAVE_AS = "pdf"                                     # "pdf", "png", "tif", or "pdf&tif"

# ------------------------------------------------

if __name__ == "__main__":
    data_path = os.path.join(DATA_FOLDER, DATA_FILE)
    for path in (IMAGE_FOLDER, data_path):
        if not os.path.exists(path):
            sys.exit(f"Can't find: {path}\nCheck the settings at the top of run_labeler.py")

    wanted = tuple(e.lower() for e in IMAGE_EXTENSIONS)
    images = [f for f in os.listdir(IMAGE_FOLDER) if f.lower().endswith(wanted)]
    if not images:
        sys.exit(f"No {', '.join(IMAGE_EXTENSIONS)} files in {IMAGE_FOLDER}")

    # Same name in two formats (GrainA.tif + GrainA.jpg) would overwrite the same output file
    bases = [os.path.splitext(f)[0].lower() for f in images]
    dupes = sorted(f for f, b in zip(images, bases) if bases.count(b) > 1)
    if dupes:
        print("Warning: these images exist in more than one format and will overwrite "
              "each other's output: " + ", ".join(dupes) + "\n")

    # The original script matches extensions case-sensitively, so pass the exact
    # spellings found in the folder (e.g. ".tif" and ".TIF")
    found_extensions = tuple(sorted({f[len(os.path.splitext(f)[0]):] for f in images}))

    process_images(
        IMAGE_FOLDER, DATA_FOLDER, DATA_FILE, SHEET_NAME,
        config=ImageAnnotatorConfig(),
        image_extension=found_extensions,
        save_fig=SAVE_AS,
    )
    print("\nDone. Labeled images are in:", os.path.join(IMAGE_FOLDER, "labeled_images"))
