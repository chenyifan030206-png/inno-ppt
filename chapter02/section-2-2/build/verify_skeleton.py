"""Audit slide formatting, template identity, package links and rendered outputs."""
import argparse
import csv
import json
import posixpath
import re
import subprocess
from pathlib import Path
from zipfile import ZipFile

from PIL import Image
from lxml import etree
from pptx import Presentation

from build_skeleton import FONT, verify_geometry
from layout_v2 import load_specs

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"a": A}
REL_URI = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def audit_package(path):
    with ZipFile(path) as package:
        names = set(package.namelist())
        for part in names:
            if not part.endswith(".rels"):
                continue
            directory = posixpath.dirname(part.removesuffix(".rels")).removesuffix("/_rels")
            if directory == "_rels":
                directory = ""
            for relation in etree.fromstring(package.read(part)):
                if relation.get("TargetMode") == "External":
                    continue
                target = relation.get("Target")
                full_path = (target.lstrip("/") if target.startswith("/") else
                             posixpath.normpath(posixpath.join(directory, target)))
                assert full_path in names, (part, target)
                if part.startswith("ppt/slides/"):
                    assert not relation.get("Type").endswith(("/video", "/audio", "/media"))
        for part in (p for p in names if re.fullmatch(r"ppt/theme/theme\d+\.xml", p)):
            for color in etree.fromstring(package.read(part)).xpath(
                    ".//a:clrScheme/a:*/a:srgbClr/@val", namespaces=NS):
                check_color(color)
    return len(names)


def check_color(value):
    red, green, blue = bytes.fromhex(value)
    assert green <= max(red, blue), f"Green RGB color {value}"


def check_font(frame, body):
    count = 0
    for para in frame.paragraphs:
        for run in para.runs:
            if not run.text:
                continue
            props = run._r.find(f"{{{A}}}rPr")
            assert run.font.name == FONT
            assert props.find(f"{{{A}}}ea").get("typeface") == FONT
            if body:
                paragraph = para._p.find(f"{{{A}}}pPr")
                assert paragraph.get("algn") == "just"
                assert paragraph.find(f"{{{A}}}lnSpc/{{{A}}}spcPct").get("val") == "150000"
                count += 1
    return count


def template_signature(element):
    node = etree.fromstring(etree.tostring(element))
    for tag in node.xpath(".//*[local-name()='tags']"):
        tag.getparent().remove(tag)
    for item in node.iter():
        for key in list(item.attrib):
            if key.startswith("{" + REL_URI + "}"):
                item.set(key, "relationship")
    return etree.tostring(node, method="c14n", exclusive=True)


def count_han(text):
    return len(re.findall(r"[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF]", text))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--template", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--manifest", type=Path, required=True)
    args = parser.parse_args()
    out = args.out.resolve()
    pptx = out / "section-2-2-v2.pptx"
    specs = load_specs()
    with args.manifest.open(encoding="utf-8", newline="") as file:
        records = list(csv.DictReader(file))
    roles = {(r["slide_id"], r["element_id"]): r["role"] for r in records}
    verify_geometry([(r["slide_id"], r["element_id"], r["role"],
                      *(float(r[key]) for key in ("x", "y", "w", "h")))
                     for r in records])
    source = Presentation(args.template).slides[2]
    deck = Presentation(pptx)
    assert len(deck.slides) == len(specs) == 23
    assert (deck.slide_width, deck.slide_height) == (12192000, 6858000)
    body_runs = tables = connectors = 0
    counts = []
    for index, (slide, spec) in enumerate(zip(deck.slides, specs), 1):
        sid = spec["id"]
        assert slide.name == sid and slide.shapes[5].text == spec["title"], sid
        assert template_signature(slide.slide_layout._element) == template_signature(
            source.slide_layout._element)
        assert template_signature(slide.slide_layout.slide_master._element) == template_signature(
            source.slide_layout.slide_master._element)
        assert len([r for r in records if r["slide_id"] == sid]) == len(slide.shapes)
        core_count = 0
        all_content = []
        for shape_index, shape in enumerate(slide.shapes):
            if shape_index < 9 and shape_index not in {4, 5}:
                assert template_signature(shape._element) == template_signature(
                    source.shapes[shape_index]._element), sid
                if hasattr(shape, "image"):
                    assert shape.image.blob == source.shapes[shape_index].image.blob
                continue
            if shape_index == 4:
                continue
            role = roles.get((sid, shape.name), "title")
            for value in shape._element.xpath(".//a:srgbClr/@val"):
                check_color(value)
            connectors += role == "tree-connector" or role == "arrow"
            if shape.has_text_frame:
                body_runs += check_font(shape.text_frame, role == "body")
                core_count += shape.text == spec["body"]
                if shape_index >= 9 and role != "asset" and not shape.text.startswith(("来源：", "厂商公开资料：")):
                    all_content.append(shape.text)
            if shape.has_table:
                tables += 1
                for row in range(len(shape.table.rows)):
                    for col in range(len(shape.table.columns)):
                        is_body = row > 0 and col > 0 and not (
                            len(shape.table.columns) == 5 and col in (2, 4))
                        cell = shape.table.cell(row, col)
                        body_runs += check_font(cell.text_frame, is_body)
                        all_content.append(cell.text)
        assert core_count == 1, f"Reviewed prose is not fully on slide {sid}"
        if sid in {"S22-018", "S22-020"}:
            assert set(re.findall(r"(?<![A-Za-z0-9])R0[1-8](?![0-9])", " ".join(all_content))) == {f"R{i:02}" for i in range(1,9)}
        counts.append([index, sid, spec["type"], count_han(spec["body"]),
                       count_han("".join(all_content))])
        with Image.open(out / "png" / f"{index:02d}_{sid}.png") as image:
            assert image.size == (1440, 810)
            image.verify()
    assets = [r for r in records if r["asset_id"]]
    expected = {aid: (s["id"], ratio) for s in specs for aid, _, ratio in s["assets"]}
    assert len(assets) == len(expected) == 11
    for item in assets:
        sid, ratio = expected[item["asset_id"]]
        assert sid == item["slide_id"]
        a, b = map(int, ratio.split(":"))
        assert abs(float(item["w"]) / float(item["h"]) - a/b) < 0.0001
    with (out / "body_counts.csv").open("w", encoding="utf-8", newline="") as file:
        writer = csv.writer(file)
        writer.writerow(["page", "slide_id", "type", "core_han", "slide_body_han"])
        writer.writerows(counts)
    audit = json.loads((out / "powerpoint_audit.json").read_text(encoding="utf-8"))
    assert not audit["overflow"]
    info = subprocess.check_output(["pdfinfo", str(out / "section-2-2-v2.pdf")]).decode("ascii", errors="replace")
    assert re.search(r"^Pages:[ \t]+23\r?$", info, flags=re.MULTILINE)
    pdf_text = subprocess.check_output(
        ["pdftotext", "-enc", "UTF-8", str(out / "section-2-2-v2.pdf"), "-"]).decode()
    for page, spec in zip(pdf_text.split("\f"), specs):
        compact = lambda text: re.sub(r"\s+", "", text)
        assert compact(spec["title"]) in compact(page), spec["id"]
    print(json.dumps({
        "slides": len(deck.slides), "package_entries": audit_package(pptx),
        "manifest_elements": len(records), "formatted_body_runs": body_runs,
        "native_tables": tables, "native_arrows_and_tree_connectors": connectors,
        "placeholders": len(assets), "powerpoint_text_regions": audit["text_regions"],
        "powerpoint_overflow": audit["overflow"], "png_pages": len(specs), "pdf_pages": 23,
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
