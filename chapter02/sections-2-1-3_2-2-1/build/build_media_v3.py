"""Apply V3 to a copy of the verified V2 deck and render with PowerPoint."""
import argparse
import re
import subprocess
from copy import deepcopy
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Pt

from build_production import MEDIA_KEYS, ROOT, manuscript, quotations, write_csv
from powerpoint import BLUE, FIELDS, contact_sheet, render, rgb
from prepare_media_v3 import DEFAULT_ASSETS, MODE, digest, read_rows
from verify_production import audit_geometry, compact, sig

DECK = "sections-2-1-3_2-2-1"
BASELINE_DIGEST = "579b6a848385ed2b440cef708fb3fefd96715a601ed2690eedf81f0188bdea26"
SAMPLE = "S213-005-15"
SAMPLE_NOTE = "不符合纳入条件43人，拒绝参加33人。"
LINK_LABEL = "点击打开官方演示（需联网）"
ADJUSTMENT_FIELDS = ("slide_id", "element_id", "before_xywh_pt", "after_xywh_pt", "reason")
DISPLAY_FIELDS = ("slide_id", "asset_id", "status", "slot_x", "slot_y", "slot_w", "slot_h",
                  "media_x", "media_y", "media_w", "media_h", "playback")


def rectangle(shape):
    return tuple(round(getattr(shape, attr) / 12700, 3) for attr in ("left", "top", "width", "height"))


def fit(slot, width, height):
    x, y, w, h = slot
    scale = min(w / width, h / height)
    dw, dh = width * scale, height * scale
    return x + (w - dw) / 2, y + (h - dh) / 2, dw, dh


def set_sole_text(shape, old, new):
    runs = [run for para in shape.text_frame.paragraphs for run in para.runs if run.text]
    assert len(runs) == 1 and runs[0].text == old
    runs[0].text = new


def patch_slides(deck, rows, tracked, adjustments):
    p02, p05 = deck.slides[1], deck.slides[4]
    assert (p02.name, p05.name) == ("S213-002", "S213-005")
    for i, x in enumerate((465, 608, 751), 1):
        arrow = p02.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, *map(Pt, (x, 283, 10, 6)))
        arrow.name = f"{p02.name}-v3-arrow-{i}"
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = rgb(BLUE)
        arrow.line.fill.background()
        rows.append((p02.name, arrow.name, "arrow", *rectangle(arrow), "pt", f"#{BLUE}", "", "V3流程"))
        adjustments.append((p02.name, arrow.name, "", rectangle(arrow), "14 pt节点间隙内添加可编辑细箭头"))
    sample = next(shape for shape in p05.shapes if shape.name == SAMPLE)
    before = rectangle(sample)
    set_sole_text(sample, "排除76人", "未纳入76人")
    sample.width = Pt(97)
    index = tracked[SAMPLE]
    row = rows[index]
    rows[index] = (*row[:3], *rectangle(sample), *row[7:])
    adjustments.append((p05.name, SAMPLE, before, rectangle(sample), "标签增加一个汉字，宽度增加18 pt；保留16 pt字号"))
    note_frame = p05.notes_slide.notes_text_frame
    note_frame.add_paragraph().text = SAMPLE_NOTE


def integrate(deck, rows, tracked, ready, assets, adjustments):
    displayed = []
    by_slide = {slide.name: slide for slide in deck.slides}
    for request in read_rows(ROOT / "asset_requests.csv"):
        aid, sid = request["asset_id"], request["slide_id"]
        asset = ready[aid]
        assert asset["slide_id"] == sid
        index = next(i for i in tracked.values() if rows[i][9] == aid)
        old = rows[index]
        slide = by_slide[sid]
        shape = next(shape for shape in slide.shapes if shape.name == old[1])
        slot = rectangle(shape)
        assert slot == tuple(float(request[key]) for key in ("x_pt", "y_pt", "w_pt", "h_pt"))
        media_rect = ("",) * 4
        if asset["status"] == "LINK_ONLY":
            # Use the native placeholder as the link surface and keep the media ID.
            assert aid.startswith("VIDEO-") and asset["source_url"] == request["source_url"]
            shape.click_action.hyperlink.address = asset["source_url"]
            paragraph = shape.text_frame.paragraphs[0]
            label = deepcopy(paragraph._p)
            label.xpath("./a:r/a:t")[0].text = LINK_LABEL
            paragraph._p.addnext(label)
            assert shape._element.xpath(".//a:hlinkClick")
            media_rect = slot
        elif asset["status"] == "READY":
            path = (assets / asset["asset_path"]).resolve()
            assert path.is_relative_to(assets.resolve()) and digest(path) == asset["sha256"]
            if aid.startswith("VIDEO-"):
                raise ValueError(f"{aid}: an embedded video requires PowerPoint playback acceptance")
            with Image.open(path) as im:
                fitted = fit(slot, *im.size)
            picture = slide.shapes.add_picture(str(path), *map(Pt, fitted))
            picture.name = shape.name
            picture._element.xpath(".//p:cNvPr")[0].set("descr", aid)
            shape._element.addprevious(picture._element)
            shape._element.getparent().remove(shape._element)
            media_rect = rectangle(picture)
            rows[index] = (*old[:2], "picture", *media_rect, *old[7:8], "等比完整显示", aid, old[10])
            if media_rect != slot:
                adjustments.append((sid, picture.name, slot, media_rect, "保留外框，实图等比居中"))
        displayed.append((sid, aid, asset["status"], *slot, *media_rect, asset["playback"]))
    return displayed


def verify(baseline, actual, rows, displayed, out):
    specs, _ = manuscript()
    asset_shapes = {(r[0], r[1]): r[9] for r in rows if r[9]}
    status = {r[1]: r[2] for r in displayed}
    slot_count = 0
    quote_count = 0
    assert len(baseline.slides) == len(actual.slides) == 21
    assert (actual.slide_width, actual.slide_height) == (baseline.slide_width, baseline.slide_height)
    for expected, got, spec in zip(baseline.slides, actual.slides, specs):
        assert expected.name == got.name == spec["id"]
        assert sig(expected.slide_layout._element) == sig(got.slide_layout._element)
        assert sig(expected.slide_layout.slide_master._element) == sig(got.slide_layout.slide_master._element)
        before_notes, after_notes = (s.notes_slide.notes_text_frame.text for s in (expected, got))
        assert after_notes == (before_notes + "\n" + SAMPLE_NOTE if spec["index"] == 5 else before_notes)
        arrows = [shape for shape in got.shapes if "-v3-arrow-" in shape.name]
        assert len(arrows) == (3 if spec["index"] == 2 else 0)
        authored = [shape for shape in got.shapes if "-v3-arrow-" not in shape.name]
        assert len(authored) == len(expected.shapes)
        for previous, current in zip(expected.shapes, authored):
            assert previous.name == current.name
            aid = asset_shapes.get((got.name, current.name))
            if aid:
                slot_count += 1
                if status[aid] == "LINK_ONLY":
                    assert current.click_action.hyperlink.address == next(
                        r["source_url"] for r in read_rows(ROOT / "asset_requests.csv") if r["asset_id"] == aid)
                    assert rectangle(previous) == rectangle(current)
                    assert current.text_frame.paragraphs[1].text == LINK_LABEL
                    current.text_frame.paragraphs[1]._p.getparent().remove(current.text_frame.paragraphs[1]._p)
                    hyperlink = current._element.xpath(".//a:hlinkClick")[0]
                    hyperlink.getparent().remove(hyperlink)
                elif status[aid] == "READY":
                    assert all(getattr(current, "crop_" + side) == 0 for side in ("left", "right", "bottom", "top"))
                    assert abs(current.width / current.height - current.image.size[0] / current.image.size[1]) < .0001
                    continue
            if current.name == SAMPLE:
                assert current.width == Pt(97)
                current.width = previous.width
                set_sole_text(current, "未纳入76人", "排除76人")
            assert sig(previous._element) == sig(current._element), (got.name, current.name)
        # Shape XML comparison above proves every original text string and formatting
        # remains identical apart from the separately checked sample-flow label.
        quote_count += len(quotations(spec["screen"]))
        png = out / "png" / f'{spec["index"]:02d}_{got.name}.png'
        with Image.open(png) as image:
            assert image.size == (1440, 810)
            image.verify()
    assert slot_count == 14 and quote_count == 172
    data = out / f"{DECK}.pdf"
    assert re.search(rb"(?m)^Pages:[ \t]+21\r?$", subprocess.check_output(["pdfinfo", str(data)]))
    pages = subprocess.check_output(["pdftotext", "-enc", "UTF-8", str(data), "-"]).decode().split("\f")
    assert all(compact(spec["title"]) in compact(page) for spec, page in zip(specs, pages))
    assert "未纳入76人" in compact(pages[4]) and "排除76人" not in compact(pages[4])
    print(f"{len(specs)} slides, {quote_count} authored blocks, {slot_count} media slots, {len(rows)} objects")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--baseline", required=True, type=Path)
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--assets", type=Path, default=DEFAULT_ASSETS)
    args = parser.parse_args()
    out = args.out.resolve()
    assert out != args.baseline.resolve().parent and digest(args.baseline) == BASELINE_DIGEST
    out.mkdir(parents=True, exist_ok=True)
    deck = Presentation(args.baseline)
    ready = {row["asset_id"]: row for row in read_rows(args.assets / "asset_ready.csv")}
    assert ready.keys() == MEDIA_KEYS.keys() and {r["status"] for r in ready.values()} <= MODE
    rows = [tuple(float(row[key]) if key in {"x","y","w","h"} else row[key] for key in FIELDS)
            for row in read_rows(ROOT / "layout_manifest.csv")]
    tracked = {r[1]: i for i, r in enumerate(rows)
               if not r[2].startswith("template") and r[2] != "title"}
    adjustments = []
    patch_slides(deck, rows, tracked, adjustments)
    displayed = integrate(deck, rows, tracked, ready, args.assets, adjustments)
    audit_geometry(rows)
    pptx = out / f"{DECK}.pptx"
    deck.save(pptx)
    write_csv(out / "media_layout_manifest.csv", FIELDS, rows)
    write_csv(out / "media_display.csv", DISPLAY_FIELDS, displayed)
    write_csv(out / "media_adjustments.csv", ADJUSTMENT_FIELDS, adjustments)
    render(pptx, out / f"{DECK}.pdf", out / "png", rows, out / "powerpoint_audit.json",
           check_rendered_tables=True)
    specs, _ = manuscript()
    contact_sheet([out / "png" / f'{s["index"]:02d}_{s["id"]}.png' for s in specs], out / "contact_sheet.png")
    verify(Presentation(args.baseline), Presentation(pptx), rows, displayed, out)
    assert digest(args.baseline) == BASELINE_DIGEST


if __name__ == "__main__":
    main()
