"""
Convert every .bmp in a folder to .tif (lossless). The .bmp originals are kept.

Double-click this file (or open it in IDLE and press F5) and pick the folder.
From PowerShell you can also give the folder:  py convert_bmp_to_tif.py "C:\\path\\to\\folder"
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
        import site
        site.addsitedir(site.getusersitepackages())
    importlib.invalidate_caches()
    print()


ensure_pillow()

from PIL import Image  # noqa: E402


def convert_folder(folder):
    bmps = sorted(f for f in os.listdir(folder) if f.lower().endswith(".bmp"))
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
            folder = filedialog.askdirectory(title="Choose the folder with .bmp files to convert")
            root.destroy()
        if folder:
            convert_folder(os.path.normpath(folder))
        else:
            print("Cancelled.")
    except Exception as e:
        print(f"\nERROR: {e}")
    if "--no-pause" not in sys.argv:
        input("\nPress Enter to close...")
