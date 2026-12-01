"""Build and render the private review deck with the original template body slide."""
import argparse
import csv
import json
from copy import deepcopy
from pathlib import Path

from PIL import Image, ImageOps
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

HERE = Path(__file__).resolve().parent
FONT = "Microsoft YaHei"
BLUE, NAVY, GOLD = "1B55DA", "0E2841", "FFDFAB"
PALE, WHITE, MUTED, RULE = "EEF3FA", "FFFFFF", "495D74", "8097B4"
BODY_TOP, BODY_BOTTOM = 76, 460
FIELDS = (
    "slide_id", "element_id", "role", "x", "y", "w", "h", "unit",
    "style", "asset_id", "notes",
)


def rgb(value):
    return RGBColor.from_string(value)


def format_text(frame, text, size, alignment, color, bold=False, margin=0):
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.margin_left = frame.margin_right = Pt(margin)
    frame.margin_top = frame.margin_bottom = Pt(0)
    paragraph = frame.paragraphs[0]
    paragraph.alignment = alignment
    paragraph._p.get_or_add_pPr().set("eaLnBrk", "1")
    paragraph._p.get_or_add_pPr().set("hangingPunct", "0")
    paragraph.line_spacing = 1.5 if alignment == PP_ALIGN.JUSTIFY else 1.0
    paragraph.space_before = paragraph.space_after = Pt(0)
    run = paragraph.add_run()
    run.text = text
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)
    props = run._r.get_or_add_rPr()
    props.set("lang", "zh-CN")
    east_asian = OxmlElement("a:ea")
    east_asian.set("typeface", FONT)
    props.append(east_asian)


def copy_body_slide(deck, source):
    slide = deck.slides.add_slide(source.slide_layout)
    replacement = deepcopy(source._element)
    rel_ids = {}
    for rel in source.part.rels.values():
        if rel.reltype.endswith("/slideLayout"):
            rel_ids[rel.rId] = next(r.rId for r in slide.part.rels.values()
                                   if r.reltype == rel.reltype)
        elif not rel.reltype.endswith("/tags"):
            target = rel.target_ref if rel.is_external else rel.target_part
            rel_ids[rel.rId] = slide.part.relate_to(target, rel.reltype, rel.is_external)
    for element in replacement.iter():
        for name, value in list(element.attrib.items()):
            if name.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"):
                if value in rel_ids:
                    element.set(name, rel_ids[value])
                else:
                    del element.attrib[name]
    for tag in replacement.xpath(".//p:tags"):
        tag.getparent().remove(tag)
    root = slide._element
    for child in list(root):
        root.remove(child)
    root.attrib.update(replacement.attrib)
    for child in replacement:
        root.append(deepcopy(child))
    slide.__dict__.pop("shapes", None)
    slide.__dict__.pop("placeholders", None)
    return slide


def normalize_theme(deck):
    """Keep original theme structure and replace the unused green accent slots."""
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    for part in deck.part.package.iter_parts():
        if "/theme/theme" not in str(part.partname) or not str(part.partname).endswith(".xml"):
            continue
        theme = etree.fromstring(part.blob)
        for accent, color in (("accent3", "52749B"), ("accent6", "8BA9D4")):
            for node in theme.xpath(f".//a:clrScheme/a:{accent}/a:srgbClr", namespaces=ns):
                node.set("val", color)
        part.blob = etree.tostring(theme, xml_declaration=True, encoding="UTF-8", standalone=True)


class Page:
    def __init__(self, slide, spec, manifest):
        self.slide = slide
        self.spec = spec
        self.manifest = manifest
        self.start = len(manifest)
        slide.name = spec["id"]

    def record(self, shape, role, style, asset="", notes="", fixed=False):
        element_id = f"{self.spec['id']}-{len(self.manifest) - self.start + 1:02d}"
        if not fixed:
            shape.name = element_id
        geometry = [round(getattr(shape, attr) / 12700, 3)
                    for attr in ("left", "top", "width", "height")]
        self.manifest.append((self.spec["id"], element_id, role, *geometry,
                              "pt", style, asset, notes))
        return shape

    def header(self, section):
        number, title = (
            self.slide.shapes[4], self.slide.shapes[5])
        section_run = number.text_frame.paragraphs[0].runs[0]
        section_run.text = section
        if len(section) > 3:
            section_run.font.size = Pt(12)
        # Match the source title offset. Extend its editable area for longer headings.
        title.width = Pt(735)
        format_text(title.text_frame, self.spec["title"], 27, PP_ALIGN.LEFT, BLUE, True, 6.5)
        for index, shape in enumerate(self.slide.shapes):
            role = {4: "template-section", 5: "title"}.get(index, "template-fixed")
            self.record(shape, role, f"{FONT} 27 pt" if index == 5 else "模板第 3 页",
                        notes=shape.name, fixed=True)

    def box(self, text, x, y, w, h, role="body", size=20, fill=None, color=NAVY,
            bold=False, asset="", notes=""):
        is_body = role == "body"
        center = role in {"asset", "arrow"}
        alignment = PP_ALIGN.JUSTIFY if is_body else PP_ALIGN.CENTER if center else PP_ALIGN.LEFT
        coordinates = tuple(Pt(n) for n in (x, y, w, h))
        if fill:
            shape = self.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *coordinates)
            shape.fill.solid()
            shape.fill.fore_color.rgb = rgb(fill)
            shape.line.fill.background()
            if asset:
                shape.line.color.rgb = rgb(RULE)
                shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        else:
            shape = self.slide.shapes.add_textbox(*coordinates)
        format_text(shape.text_frame, text, size, alignment, color, bold, 12 if fill else 0)
        style = f"{FONT} {size} pt #{color}"
        if is_body:
            style += " just 1.5"
        if fill:
            style += f" / #{fill}"
        return self.record(shape, role, style, asset, notes)

    def block(self, x, y, w, h, color, role):
        shape = self.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *map(Pt, (x, y, w, h)))
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(color)
        shape.line.fill.background()
        self.record(shape, role, f"#{color}")

    def label(self, text, x, y, w, h, size=21, fill=None):
        self.box(text, x, y, w, h, "label", size, fill, BLUE, True)

    def arrow(self, x, y, w=28):
        shape = self.slide.shapes.add_shape(
            MSO_SHAPE.RIGHT_ARROW, *map(Pt, (x + 3, y + 17, w - 6, 10)))
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(BLUE)
        shape.line.fill.background()
        self.record(shape, "arrow", f"#{BLUE}")

def render(pptx, pdf, png_dir, rows, audit_path, *, check_rendered_tables=False):
    import win32com.client

    png_dir.mkdir(exist_ok=True)
    app = win32com.client.Dispatch("PowerPoint.Application")
    deck = app.Presentations.Open(str(pptx), -1, 0, 0)
    geometry = {(r[0], r[1]): r for r in rows}
    overflows = []
    table_size_checks = 0
    checks = 0

    def check(frame, bounds, sid, name):
        nonlocal checks
        measured = frame.TextRange
        if not measured.Text.strip():
            return
        checks += 1
        x, y, w, h = bounds
        edges = (x - measured.BoundLeft, y - measured.BoundTop,
                 measured.BoundLeft + measured.BoundWidth - x - w,
                 measured.BoundTop + measured.BoundHeight - y - h)
        if max(edges) > 1.0:
            overflows.append(f"{sid}/{name}: {max(edges):.2f} pt")

    try:
        deck.SaveAs(str(pdf), 32)
        for slide in deck.Slides:
            sid = slide.Name
            slide.Export(str(png_dir / f"{slide.SlideIndex:02d}_{sid}.png"), "PNG", 1440, 810)
            for shape in slide.Shapes:
                row = geometry.get((sid, shape.Name))
                if shape.HasTable:
                    if check_rendered_tables:
                        assert row is not None, shape.Name
                        table_size_checks += 1
                        actual = (shape.Left, shape.Top, shape.Width, shape.Height)
                        if any(abs(got - planned) > 0.5 for got, planned in zip(actual, row[3:7])):
                            overflows.append(f"{sid}/{shape.Name}: PowerPoint changed table bounds {row[3:7]} to {actual}")
                    table = shape.Table
                    for ri in range(1, table.Rows.Count + 1):
                        height = table.Rows(ri).Height
                        for ci in range(1, table.Columns.Count + 1):
                            # Centered cell text uses a vertical origin at the cell midpoint.
                            width = table.Columns(ci).Width
                            check(table.Cell(ri, ci).Shape.TextFrame2, (0, -height / 2, width, height),
                                  sid, f"{shape.Name}[{ri},{ci}]")
                elif shape.HasTextFrame and (row or shape.Name in {"文本框 72", "灯片编号占位符 37"}):
                    check(shape.TextFrame2, (shape.Left, shape.Top, shape.Width, shape.Height),
                          sid, shape.Name)
        audit_path.write_text(json.dumps({"renderer": f"PowerPoint {app.Version}",
                                          "text_regions": checks, "table_size_checks": table_size_checks,
                                          "overflow": overflows},
                                         ensure_ascii=False, indent=2), encoding="utf-8")
    finally:
        deck.Close()
    if overflows:
        raise ValueError("PowerPoint text overflow: " + "; ".join(overflows))


def contact_sheet(images, path):
    width, height = 384, 216
    sheet = Image.new("RGB", (3 * width, ((len(images) + 2) // 3) * height), "white")
    for index, image in enumerate(images):
        with Image.open(image) as source:
            thumb = ImageOps.contain(source.convert("RGB"), (width, height))
        sheet.paste(thumb, (index % 3 * width, index // 3 * height))
    sheet.save(path)


def verify_geometry(rows):
    by_slide = {}
    for sid, eid, role, x, y, w, h, *_ in rows:
        if role.startswith("template") or role == "title":
            continue
        if not (x >= 0 and y >= BODY_TOP and x + w <= 960 and y + h <= BODY_BOTTOM):
            raise ValueError(f"Body element outside safe area: {eid}")
        for other, ox, oy, ow, oh in by_slide.setdefault(sid, []):
            overlap_w = min(x + w, ox + ow) - max(x, ox)
            overlap_h = min(y + h, oy + oh) - max(y, oy)
            if min(overlap_w, overlap_h) > 0.05:
                raise ValueError(f"Unintended overlap: {eid} and {other}")
        by_slide[sid].append((eid, x, y, w, h))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--template", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--manifest", type=Path, required=True)
    args = parser.parse_args()
    out = args.out.resolve()
    out.mkdir(parents=True, exist_ok=True)
    from layout_v2 import draw, load_specs, planning, source_links

    specs = load_specs()
    links_by_id = source_links()
    deck = Presentation(args.template)
    if (deck.slide_width, deck.slide_height) != (12192000, 6858000):
        raise ValueError("Unexpected template dimensions")
    original_count = len(deck.slides)
    source = deck.slides[2]
    if len(source.shapes) != 9 or source.shapes[5].name != "文本框 72":
        raise ValueError("Unexpected template slide 3 structure")
    rows = []
    for index, spec in enumerate(specs, start=1):
        slide = copy_body_slide(deck, source)
        page = Page(slide, spec, rows)
        page.header(spec["section"])
        draw(page, spec)
        links = "\n".join(url for key in spec["source"].split() for url in links_by_id.get(key, []))
        notes = f"{spec['id']}\n来源 {spec['source']}\n{links}"
        if spec["id"] == "S22-016":
            notes += "\nMoSCoW 还含第四类：本次不做。"
        if spec["id"] == "S22-020":
            notes += "\n" + spec["fields"]["来源字典"] + "\nE6 为维护便利（案例假设）。"
        slide.notes_slide.notes_text_frame.text = notes
    for _ in range(original_count):
        slide_id = deck.slides._sldIdLst[0]
        deck.part.drop_rel(slide_id.rId)
        deck.slides._sldIdLst.remove(slide_id)
    normalize_theme(deck)
    verify_geometry(rows)
    pptx = out / "section-2-2-v2.pptx"
    deck.save(pptx)
    with args.manifest.open("w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow(FIELDS)
        writer.writerows(rows)
    png_dir = out / "png"
    render(pptx, out / "section-2-2-v2.pdf", png_dir, rows, out / "powerpoint_audit.json")
    planning(specs)
    contact_sheet(sorted(png_dir / f"{i:02d}_{s['id']}.png" for i, s in enumerate(specs, 1)),
                  out / "contact_sheet.png")


if __name__ == "__main__":
    main()
