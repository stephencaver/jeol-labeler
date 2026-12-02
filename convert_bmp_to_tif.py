"""
Convert every .bmp in a folder to .tif (lossless). The .bmp originals are kept.

Windows: double-click this file (or open it in IDLE and press F5) and pick the folder.
Mac: right-click this file, choose Open With > IDLE, then press F5.
You can also give the folder:  py convert_bmp_to_tif.py "C:\\path\\to\\folder"  (PowerShell)
                          or:  python3 convert_bmp_to_tif.py "/path/to/folder"  (Mac Terminal)
"""
import importlib.util
import os
import subprocess
import sys


def ensure_pillow():
    """Install Pillow if it's missing (first run on a new computer)."""
    if importlib.util.find_spec("PIL") is not None:
        return
    print("First-time setup: installing pillow (this takes a minute)...\n")
    cmd = [sys.executable, "-m", "pip", "install", "pillow"]
    try:
        subprocess.check_call(cmd)
    except subprocess.CalledProcessError:
        # Python installed for all users needs --user without admin rights
        subprocess.check_call(cmd + ["--user"])
    # pip may have used the per-user folder, which Python only searches if it existed
    # at startup
    import site
    if site.ENABLE_USER_SITE is not False:
        site.addsitedir(site.getusersitepackages())
    importlib.invalidate_caches()
    print()


ensure_pillow()

from PIL import Image  # noqa: E402


def convert_folder(folder):
    # skip hidden files, e.g. the "._name.bmp" copies a Mac leaves on USB sticks
    bmps = sorted(f for f in os.listdir(folder)
                  if f.lower().endswith(".bmp") and not f.startswith("."))
    if not bmps:
        print(f"No .bmp files in {folder}")
        return
    for name in bmps:
        out = os.path.join(folder, os.path.splitext(name)[0] + ".tif")
        if os.path.exists(out):
            print(f"skipped {name}: {os.path.basename(out)} already exists")
            continue
        with Image.open(os.path.join(folder, name)) as im:
            # 8-bit BMPs are often stored with a gray color table; save those as plain grayscale
            if im.mode == "P":
                rgb = im.convert("RGB")
                im = rgb.convert("L") if rgb.convert("L").convert("RGB").tobytes() == rgb.tobytes() else rgb
            im.save(out, compression="tiff_lzw")  # LZW is lossless
        print(f"converted {name} -> {os.path.basename(out)}")
    print(f"\nDone: {len(bmps)} .bmp file(s) checked in {folder}")


if __name__ == "__main__":
    try:
        if len(sys.argv) > 1:
            folder = sys.argv[1]
        else:
            import tkinter as tk
            from tkinter import filedialog
            root = tk.Tk()
            root.withdraw()
            root.attributes("-topmost", True)
            root.update()
            title = "Choose the folder with .bmp files to convert"
            print(title + "...")
            # Mac dialogs don't show their title, so show it as a message there
            extra = {"message": title} if sys.platform == "darwin" else {}
            folder = filedialog.askdirectory(title=title, **extra)
            root.destroy()
        if folder:
            convert_folder(os.path.normpath(folder))
        else:
            print("Cancelled.")
    except Exception as e:
        print(f"\nERROR: {e}")
    if "--no-pause" not in sys.argv:
        try:
            input("\nPress Enter to close...")
        except EOFError:
            pass
