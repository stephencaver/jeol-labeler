"""
Tests for jeol_labeler.py. All data is generated: fake JEOL images, .txt metadata
files and Excel sheets laid out like real JEOL exports.

Run from the repo root:  py -m pytest
"""
import os
import sys

import numpy as np
import pandas as pd
import pytest
from openpyxl import Workbook
from PIL import Image

os.environ.setdefault("MPLBACKEND", "Agg")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import jeol_labeler as jl  # noqa: E402

W, H = 1280, 960
BAR_PX, BAR_UM = 120, 100          # 1.2 px per micron
PX_PER_UM = BAR_PX / BAR_UM


# ---------------------------------------------------------------- helpers

def make_image(folder, name, stage_x, stage_y, ext=".tif", with_txt=True, data_bar=64):
    """Write a JEOL-style image (photo + data bar below) and its .txt metadata."""
    rng = np.random.default_rng(0)
    pixels = (140 + rng.normal(0, 6, (H + data_bar, W))).clip(0, 255).astype(np.uint8)
    Image.fromarray(pixels).save(os.path.join(folder, name + ext))
    if with_txt:
        with open(os.path.join(folder, name + ".txt"), "w") as f:
            f.write(f"$CM_FULL_SIZE {W} {H}\n$CM_STAGE_POS {stage_x} {stage_y} 11.0\n"
                    f"$$SM_MICRON_BAR {BAR_PX}\n$$SM_MICRON_MARKER {BAR_UM}um\n")


def stage_for_pixel(px, py, stage_x, stage_y):
    """Inverse of the script's mapping: image pixel -> stage X/Y (mm)."""
    return (stage_x - (px - W / 2) / (1000 * PX_PER_UM),
            stage_y + (py - H / 2) / (1000 * PX_PER_UM))


def write_jeol_excel(path, rows, x_col="X-POS", y_col="Y-POS", header_row=3):
    """Excel laid out like a JEOL export: .MDB path in row 1, headers further down."""
    wb = Workbook()
    wb.active.title = "Sheet1"                       # empty first sheet, like the real files
    ws = wb.create_sheet("Sheet2")
    ws.cell(1, 1, r"D:\UserData\External\Session\session.MDB")
    headers = ["Point", "Comment", "SiO2", "SAMPLE", x_col, y_col, "Z-POS"]
    for c, h in enumerate(headers, 1):
        ws.cell(header_row, c, h)
    for r, (sample, x, y) in enumerate(rows, header_row + 1):
        for c, v in enumerate([r, "", 37.2, sample, x, y, 11.0], 1):
            ws.cell(r, c, v)
    wb.save(path)


# ---------------------------------------------------------------- reading inputs

def test_header_row_found_below_mdb_path_and_hyphen_columns(tmp_path):
    path = tmp_path / "data.xlsx"
    write_jeol_excel(path, [("Un 1 A_BSE1_grt1", 30.0, 20.0)], header_row=6)
    data, sheet = jl.load_data(str(path))
    assert sheet == "Sheet2"
    assert data.attrs["header_row"] == 6
    assert list(data.columns) == ["SAMPLE", "X_POS", "Y_POS"]
    assert data.iloc[0]["SAMPLE"] == "Un 1 A_BSE1_grt1"


def test_column_names_ignore_case_spaces_hyphens_underscores():
    df = pd.DataFrame({" sample ": ["a_1"], "x_pos": [1.0], "Y POS": [2.0]})
    data = jl.prepare_data(df)
    assert data.iloc[0].tolist() == ["a_1", 1.0, 2.0]


def test_blank_numeric_and_repeated_header_rows_are_dropped():
    df = pd.DataFrame({"SAMPLE": ["A_1", None, 12345, "SAMPLE", "A_2"],
                       "X_POS": [1, 1, 1, "X_POS", 2], "Y_POS": [1, 1, 1, "Y_POS", 2]})
    data = jl.prepare_data(df)
    assert data["SAMPLE"].tolist() == ["A_1", "12345", "A_2"]


def test_missing_columns_error_shows_what_the_sheet_starts_with(tmp_path):
    path = tmp_path / "bad.xlsx"
    pd.DataFrame({"Sample Name": ["x"], "Stage X": [1], "Stage Y": [2]}).to_excel(path, index=False)
    with pytest.raises(ValueError, match="Sample Name"):
        jl.load_data(str(path))


def test_read_metadata_reports_missing_fields(tmp_path):
    txt = tmp_path / "img.txt"
    txt.write_text(f"$CM_FULL_SIZE {W} {H}\n")
    with pytest.raises(ValueError, match="CM_STAGE_POS"):
        jl.read_metadata(str(txt))


def test_find_images_all_formats_any_case_prefers_tif(tmp_path):
    for name in ["A.tif", "B.TIFF", "C.png", "D.JPG", "E.bmp", "F.tif", "F.jpg", "notes.docx"]:
        (tmp_path / name).write_bytes(b"")
    assert jl.find_images(str(tmp_path)) == ["A.tif", "B.TIFF", "C.png", "D.JPG", "E.bmp", "F.tif"]
    assert jl.find_images(str(tmp_path), ".tif") == ["A.tif", "F.tif"]
    assert jl.find_images(str(tmp_path), ["jpg", ".png"]) == ["C.png", "D.JPG", "F.jpg"]


def test_find_images_skips_hidden_and_mac_dot_underscore_files(tmp_path):
    for name in ["BSE19.tif", "._BSE19.tif", ".DS_Store", ".hidden.png"]:
        (tmp_path / name).write_bytes(b"")
    assert jl.find_images(str(tmp_path)) == ["BSE19.tif"]


# ---------------------------------------------------------------- platform helpers

def test_clean_typed_path_strips_quotes_and_spaces():
    assert jl.clean_typed_path('  "C:\\Lab Data\\images"  ') == "C:\\Lab Data\\images"
    assert jl.clean_typed_path("'/Users/lab/images' ") == "/Users/lab/images"


@pytest.mark.skipif(os.name == "nt", reason="Mac/Linux Terminal escaping")
def test_clean_typed_path_undoes_terminal_backslashes(tmp_path):
    folder = tmp_path / "My Data (2)"
    folder.mkdir()
    dragged = str(folder).replace(" ", "\\ ").replace("(", "\\(").replace(")", "\\)") + " "
    assert jl.clean_typed_path(dragged) == str(folder)


def test_open_folder_uses_the_platform_file_browser(tmp_path, monkeypatch):
    calls = []
    monkeypatch.setattr(jl.os, "startfile", lambda f: calls.append(("startfile", f)), raising=False)
    monkeypatch.setattr(jl.subprocess, "Popen", lambda cmd: calls.append(tuple(cmd)))
    jl.open_folder(str(tmp_path))
    assert calls == [("startfile", str(tmp_path))]

    calls.clear()
    monkeypatch.delattr(jl.os, "startfile")
    monkeypatch.setattr(jl.sys, "platform", "darwin")
    jl.open_folder(str(tmp_path))
    assert calls == [("open", str(tmp_path))]


# ---------------------------------------------------------------- names and labels

@pytest.mark.parametrize("sample, image, expected", [
    ("Un   53  GC-2C_BSE19_grt108", "GC-2C_BSE19", "grt108"),
    ("Un 36 17WM4_BSE10_bt(take2)49", "17WM4_BSE10", "bt(take2)49"),
    ("Un 41 WM24-05A_BSE12_grt55", "BSE12", "grt55"),
    ("Grain.B(2)-1", "Grain.B(2)", "1"),
])
def test_short_label(sample, image, expected):
    pattern = jl.re.escape(image) + "[-_.]"
    assert jl._short_label(sample, [pattern]) == expected


@pytest.mark.parametrize("base, parent", [
    ("BSE9a", "BSE9"), ("BSE11b", "BSE11"), ("BSE9", None),
    ("Zircon_Test", None), ("BSE_GC-1A_Big1", None),
])
def test_parent_name(base, parent):
    assert jl.parent_name(base) == parent


# ---------------------------------------------------------------- label layout

def test_isolated_points_get_plain_labels():
    out = jl.callout_layout([100, 600], [100, 500], [50, 50], 17, W, H, 2.8)
    assert all(d["leader"] is None for d in out)
    assert jl.callout_layout.last_crowded == 0


def test_point_near_right_edge_labels_to_the_left():
    out = jl.callout_layout([W - 20], [400], [50], 17, W, H, 2.8)
    assert out[0]["ha"] == "right" and out[0]["x"] < W - 20


def test_crowded_points_get_ordered_leader_lines():
    xs = [500 + 12 * i for i in range(8)]
    ys = [400 + (i % 2) * 15 for i in range(8)]
    out = jl.callout_layout(xs, ys, [50] * 8, 17, W, H, 2.8)
    assert jl.callout_layout.last_crowded == 1
    assert all(d["leader"] for d in out)
    for side in ("bottom", "top"):            # each row keeps the points' left-to-right order
        row = sorted((xs[i], d["x"]) for i, d in enumerate(out) if d["va"] == side)
        assert [lx for _, lx in row] == sorted(lx for _, lx in row)
    assert all(0 <= d["x"] <= W and 0 <= d["y"] <= H for d in out)


def test_cluster_at_top_edge_is_labeled_below():
    xs, ys = [300, 315, 330], [12, 20, 15]
    out = jl.callout_layout(xs, ys, [50] * 3, 17, W, H, 2.8)
    assert all(d["va"] == "top" and d["y"] > max(ys) for d in out)


# ---------------------------------------------------------------- whole run

def test_end_to_end(tmp_path):
    images = tmp_path / "images"
    images.mkdir()
    make_image(images, "GC-2C_BSE19", 30.0, 20.0)
    make_image(images, "GC-2C_BSE19", 30.0, 20.0, ext=".jpg", with_txt=False)  # duplicate format
    make_image(images, "BSE9a", 40.0, 20.0, ext=".bmp")
    make_image(images, "BSE9b", 41.2, 20.0)
    make_image(images, "NoMeta", 0, 0, with_txt=False)

    rows = [
        ("Un 53  GC-2C_BSE19_grt108", *stage_for_pixel(400, 300, 30.0, 20.0)),
        ("Un 53  GC-2C_BSE19_grt109", *stage_for_pixel(5000, 300, 30.0, 20.0)),  # off image
        ("Un 29  17WM4_BSE9_grt43", *stage_for_pixel(300, 300, 40.0, 20.0)),      # in BSE9a
        ("Un 29  17WM4_BSE9_grt44", *stage_for_pixel(300, 300, 41.2, 20.0)),      # in BSE9b
        ("Un 29  17WM4_BSE9_grt45", 60.0, 60.0),                                 # in neither
        ("Un 12  FOO_BSE5_grt1", 1.0, 1.0),                                      # no image
    ]
    write_jeol_excel(tmp_path / "data.xlsx", rows)

    results = jl.process_images(str(images), str(tmp_path), "data.xlsx", save_fig="png")
    by_name = {name: (msg, ok) for name, msg, ok in results}

    assert set(by_name) == {"BSE9a.bmp", "BSE9b.tif", "GC-2C_BSE19.tif", "NoMeta.tif"}
    assert by_name["GC-2C_BSE19.tif"][0].startswith("2 points, 1 outside the image")
    assert "1 of 3 BSE9 points fall inside" in by_name["BSE9a.bmp"][0]
    assert "1 of 3 BSE9 points fall inside" in by_name["BSE9b.tif"][0]
    assert by_name["NoMeta.tif"] == ("SKIPPED: no NoMeta.txt next to the image", False)

    out = images / "labeled_images"
    assert sorted(os.listdir(out)) == ["BSE9a_labeled.png", "BSE9b_labeled.png",
                                       "GC-2C_BSE19_labeled.png", "problems.txt"]

    problems = (out / "problems.txt").read_text(encoding="utf-8-sig")
    assert "4 problems found." in problems
    assert "NoMeta.tif: no NoMeta.txt next to the image" in problems
    assert "GC-2C_BSE19.tif: Un 53  GC-2C_BSE19_grt109" in problems
    assert "\n  Un 12  FOO_BSE5_grt1\n" in problems
    assert "\n  Un 29  17WM4_BSE9_grt45\n" in problems


def test_problem_list_says_when_there_are_none(tmp_path):
    make_image(tmp_path, "BSE19", 30.0, 20.0)
    write_jeol_excel(tmp_path / "data.xlsx", [("Un 1  BSE19_grt1", *stage_for_pixel(400, 300, 30.0, 20.0))])
    jl.process_images(str(tmp_path), str(tmp_path), "data.xlsx", save_fig="png")
    text = (tmp_path / "labeled_images" / "problems.txt").read_text(encoding="utf-8-sig")
    assert "No problems found" in text

    jl.process_images(str(tmp_path), str(tmp_path), "data.xlsx", save_fig="png",
                      save_problems=False)  # turned off: nothing new written
    os.remove(tmp_path / "labeled_images" / "problems.txt")
    jl.process_images(str(tmp_path), str(tmp_path), "data.xlsx", save_fig="png",
                      save_problems=False)
    assert not (tmp_path / "labeled_images" / "problems.txt").exists()


def test_problem_list_records_an_error_that_stops_the_run(tmp_path):
    make_image(tmp_path, "BSE19", 30.0, 20.0)
    write_jeol_excel(tmp_path / "data.xlsx", [], x_col="EAST")  # no X-POS column
    with pytest.raises(ValueError):
        jl.process_images(str(tmp_path), str(tmp_path), "data.xlsx", save_fig="png")
    text = (tmp_path / "labeled_images" / "problems.txt").read_text(encoding="utf-8-sig")
    assert "The run stopped before labeling any images" in text
    assert "X" in text.split("stopped", 1)[1]


def test_pickers_show_their_title_as_a_message_on_mac(monkeypatch):
    seen = []

    def dialog(**options):
        seen.append(options)
        return "/picked"

    monkeypatch.setattr(jl.sys, "platform", "darwin")
    assert jl._pick(dialog, "Choose it", initialdir="/") == "/picked"
    assert seen == [{"title": "Choose it", "message": "Choose it", "initialdir": "/"}]

    def old_tk_dialog(**options):  # a Tk that doesn't know -message
        if "message" in options:
            raise RuntimeError('bad option "-message"')
        return "/picked"

    assert jl._pick(old_tk_dialog, "Choose it") == "/picked"

    seen.clear()
    monkeypatch.setattr(jl.sys, "platform", "win32")
    jl._pick(dialog, "Choose it")
    assert seen == [{"title": "Choose it"}]


# ---------------------------------------------------------------- scale bar placement

BAR_BLOCK = (150, 50)   # scale bar plus its text, in image pixels


def _spot(xs, ys, boxes=(), leaders=(), corner="auto"):
    return jl.scalebar_spot(*BAR_BLOCK, W, H, xs, ys, list(boxes), list(leaders), 2.8, corner)


def _inside(xs, ys, left, top):
    return [left <= x <= left + BAR_BLOCK[0] and top <= y <= top + BAR_BLOCK[1]
            for x, y in zip(xs, ys)]


def test_scale_bar_stays_bottom_left_when_clear():
    left, top, where, clash = _spot([600], [400])
    assert (where, clash) == ("bottom-left", 0)
    assert left < W / 2 and top > H / 2


def test_scale_bar_moves_to_a_clear_corner():
    # points in the bottom-left corner: the bar goes bottom-right instead
    xs, ys = [80, 120, 150], [880, 890, 900]
    left, top, where, clash = _spot(xs, ys)
    assert (where, clash) == ("bottom-right", 0)
    assert not any(_inside(xs, ys, left, top))
    # both bottom corners taken: top-left
    xs, ys = xs + [W - 100, W - 150], ys + [880, 900]
    assert _spot(xs, ys)[2:] == ("top-left", 0)


def test_scale_bar_avoids_labels_and_leader_lines():
    label = (60, 870, 200, 890)                          # a label in the bottom-left corner
    assert _spot([], [], boxes=[label])[2] == "bottom-right"
    line = [(W - 300, 400), (W - 120, 900)]              # a leader line through bottom-right
    assert _spot([], [], boxes=[label], leaders=[line])[2] == "top-left"


def test_scale_bar_uses_an_edge_when_every_corner_is_crowded():
    xs = [100, W - 100, 100, W - 100]
    ys = [H - 80, H - 80, 80, 80]
    left, top, where, clash = _spot(xs, ys)
    assert where in ("bottom", "top") and clash == 0
    assert not any(_inside(xs, ys, left, top))


def test_scale_bar_reports_when_nothing_is_clear():
    xs = [x for x in range(0, W, 40) for _ in (0, 1)]
    ys = [y for _ in range(0, W, 40) for y in (H - 70, 70)]
    assert _spot(xs, ys)[3] > 0


def test_scale_bar_corner_can_be_fixed():
    left, top, where, clash = _spot([80], [890], corner="bottom-left")
    assert where == "bottom-left" and clash == 1


def test_scale_bar_clear_of_points_in_a_rendered_image(tmp_path):
    make_image(tmp_path, "BSE1", 30.0, 20.0)
    pixels = [(70 + 20 * i, 880 + 10 * (i % 3)) for i in range(6)]      # bottom-left crowd
    rows = [(f"Un {i}  A_BSE1_grt{i}", *stage_for_pixel(px, py, 30.0, 20.0))
            for i, (px, py) in enumerate(pixels)]
    path = tmp_path / "data.xlsx"
    write_jeol_excel(path, rows)
    data, _ = jl.load_data(str(path))
    r = jl.label_image(str(tmp_path), "BSE1.tif", data, save_fig="png", show_bbox=False)
    assert r["scalebar"] != "bottom-left" and r["scalebar_clash"] == 0


def test_output_formats_reads_the_save_as_setting():
    assert jl.SAVE_AS == "png"
    assert jl.output_formats("png") == ["png"]
    assert jl.output_formats("png&pdf") == ["png", "pdf"]
    assert jl.output_formats(" PNG & .pdf ") == ["png", "pdf"]
    assert jl.output_formats("pdf&tif") == ["pdf", "tif"]
    assert jl.output_formats("tiff,png+png") == ["tif", "png"]
    for bad in ["", "jpeg", "png&docx"]:
        with pytest.raises(ValueError, match="SAVE_AS"):
            jl.output_formats(bad)


def test_png_and_pdf_are_saved_together(tmp_path):
    make_image(tmp_path, "BSE19", 30.0, 20.0)
    write_jeol_excel(tmp_path / "data.xlsx", [("Un 1  BSE19_grt1", *stage_for_pixel(400, 300, 30.0, 20.0))])
    jl.process_images(str(tmp_path), str(tmp_path), "data.xlsx", save_fig="png&pdf")
    out = tmp_path / "labeled_images"
    assert sorted(os.listdir(out)) == ["BSE19_labeled.pdf", "BSE19_labeled.png", "problems.txt"]
    assert (out / "BSE19_labeled.png").read_bytes()[:4] == b"\x89PNG"
    assert (out / "BSE19_labeled.pdf").read_bytes()[:4] == b"%PDF"


def test_a_mistyped_save_as_stops_before_labeling(tmp_path):
    make_image(tmp_path, "BSE19", 30.0, 20.0)
    write_jeol_excel(tmp_path / "data.xlsx", [("Un 1  BSE19_grt1", *stage_for_pixel(400, 300, 30.0, 20.0))])
    with pytest.raises(ValueError, match='"png&pdf"'):
        jl.process_images(str(tmp_path), str(tmp_path), "data.xlsx", save_fig="pnf")
    assert os.listdir(tmp_path / "labeled_images") == ["problems.txt"]
