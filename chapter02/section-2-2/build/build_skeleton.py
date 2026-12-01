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
LINKS = {
    "N4": "https://www.nasa.gov/reference/4-0-system-design-processes/",
    "N5": "https://www.nasa.gov/reference/5-0-product-realization/",
    "ISO": "https://www.iso.org/standard/12100",
    "M": "https://www.agilebusiness.org/resource/what-is-moscow-prioritization/",
}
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
    paragraph.line_spacing = 1.5 if alignment == PP_ALIGN.JUSTIFY else 1.0
    paragraph.space_before = paragraph.space_after = Pt(0)
    run = paragraph.add_run()
    run.text = text
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)
    props = run._r.get_or_add_rPr()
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
        self.record(shape, role, style, asset, notes)

    def block(self, x, y, w, h, color, role):
        shape = self.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, *map(Pt, (x, y, w, h)))
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(color)
        shape.line.fill.background()
        self.record(shape, role, f"#{color}")

    def asset(self, x, y, w, h, ratio):
        aid, subject, use = self.spec["asset"]
        self.box(f"{subject}\n{aid}   {ratio}", x, y, w, h, "asset", 16, PALE, MUTED,
                 asset=aid, notes=f"{ratio}；{use}；来源和授权待后续审核")

    def note(self, text):
        self.box(text, 68, 390, 824, 61, size=18)

    def label(self, text, x, y, w, h, size=21, fill=None):
        self.box(text, x, y, w, h, "label", size, fill, BLUE, True)

    def arrow(self, x, y, w=28):
        shape = self.slide.shapes.add_shape(
            MSO_SHAPE.RIGHT_ARROW, *map(Pt, (x + 3, y + 17, w - 6, 10)))
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(BLUE)
        shape.line.fill.background()
        self.record(shape, "arrow", f"#{BLUE}")

    def hero(self, copy):
        self.label(copy[0], 68, 144, 376, 114, 29)
        self.box(copy[1], 68, 266, 376, 72, size=20)
        self.asset(490, 110, 402, 301.5, "4:3")

    def scene(self, copy):
        self.asset(68, 110, 400, 300, "4:3")
        y = 108
        for text in copy:
            self.box(text, 510, y, 382, 97, size=20)
            y += 101

    def flow(self, copy):
        *items, note = copy
        count = len(items) // 2
        gap = 34
        width = (824 - gap * (count - 1)) / count
        for i in range(count):
            x = 68 + i * (width + gap)
            self.label(items[2 * i], x, 151, width, 53, 20, PALE)
            self.box(items[2 * i + 1], x + 7, 216, width - 8, 131, size=18)
            if i < count - 1:
                self.arrow(x + width + 3, 155)
        self.note(note)

    def split(self, copy):
        for x, title, body in zip((68, 505), copy[::2], copy[1::2]):
            self.label(title, x, 119, 387, 50, 22, PALE)
            self.box(body, x + 8, 188, 371, 147, size=21)
        self.note(copy[4])

    def table(self, copy):
        values, note = copy
        nrows, ncols = len(values), len(values[0])
        widths = {
            "S22-005": (207, 222, 395),
            "S22-010": (155, 244, 139, 286),
            "S22-014": (112, 356, 356),
            "S22-018": (214, 132, 478),
            "S22-020": (205, 234, 88, 180, 117),
        }[self.spec["id"]]
        shape = self.slide.shapes.add_table(nrows, ncols, Pt(68), Pt(106), Pt(824), Pt(54 * nrows))
        table = shape.table
        table.first_row = table.horz_banding = False
        for col, width in zip(table.columns, widths):
            col.width = Pt(width)
        for row in range(nrows):
            table.rows[row].height = Pt(54)
            for col, value in enumerate(values[row]):
                cell = table.cell(row, col)
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(NAVY if row == 0 else WHITE if row % 2 else PALE)
                is_label = row == 0 or col == 0 or (ncols == 5 and col in (2, 4))
                align = PP_ALIGN.LEFT if is_label else PP_ALIGN.JUSTIFY
                format_text(cell.text_frame, value, 17 if row == 0 else 18, align,
                            WHITE if row == 0 else NAVY, row == 0, 12)
                cell.margin_left = cell.margin_right = Pt(12)
                cell.margin_top = cell.margin_bottom = Pt(0)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.text_frame.paragraphs[0].line_spacing = 1.5
        self.record(shape, "table", f"{FONT} 17/18 pt，说明单元格 just 1.5",
                    notes="各列宽 pt " + "/".join(map(str, widths)))
        self.note(note)

    def layers(self, copy):
        for index, (title, body) in enumerate(zip(copy[::2], copy[1::2])):
            y = 111 + 108 * index
            self.label(title, 68, y, 212, 70, 22, GOLD if index == 0 else PALE)
            self.box(body, 308, y, 560, 70, size=22)

    def tree(self, copy):
        self.label(copy[0], 280, 107, 400, 65, 22, PALE)
        self.block(479, 172, 2, 38, RULE, "tree-connector")
        self.block(265, 210, 430, 2, RULE, "tree-connector")
        for x, title, child in zip((68, 498), copy[1::2], copy[2::2]):
            self.block(x + 197, 212, 2, 22, RULE, "tree-connector")
            self.label(title, x, 234, 394, 55, 21, PALE)
            actions = child.split("　　")
            step = 394 / len(actions)
            first_center = x + step / 2
            self.block(x + 196, 289, 2, 23, RULE, "tree-connector")
            self.block(first_center, 312, step * (len(actions) - 1), 2, RULE,
                       "tree-connector")
            for i, action in enumerate(actions):
                center = first_center + i * step
                self.block(center - 1, 314, 2, 24, RULE, "tree-connector")
                self.box(action, x + i * step + 7, 338, step - 14, 51, "label", 19, PALE)

    def grid(self, copy):
        for i, (title, body) in enumerate(zip(copy[:-1:2], copy[1:-1:2])):
            x, y = 68 + (i % 3) * 282, 119 + (i // 3) * 126
            self.label(title, x, y, 248, 42, 21, PALE)
            self.box(body, x + 6, y + 46, 236, 54, size=19)
        self.note(copy[-1])

    def timing(self, copy):
        self.label(copy[0], 68, 105, 231, 46, 17)
        self.arrow(305, 106, 37)
        self.label(copy[1], 354, 105, 232, 46, 17)
        self.block(68, 159, 492, 2, RULE, "time-axis")
        for index, (label, value, color) in enumerate(zip(copy[2:4], (180, 120), (RULE, BLUE))):
            y = 202 + 78 * index
            self.label(label, 68, y, 248, 34, 18)
            self.block(68, y + 36, 420 * value / 180, 18, color, "comparison-bar")
        self.asset(590, 144, 302, 169.875, "16:9")
        self.note(copy[4])


def render(pptx, pdf, png_dir, rows, audit_path):
    import win32com.client

    png_dir.mkdir(exist_ok=True)
    app = win32com.client.Dispatch("PowerPoint.Application")
    deck = app.Presentations.Open(str(pptx), -1, 0, 0)
    geometry = {(r[0], r[1]): r for r in rows}
    overflows = []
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
                                          "text_regions": checks, "overflow": overflows},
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
    specs = json.loads((HERE / "slides.json").read_text(encoding="utf-8"))
    if len(specs) != 22 or len({s["id"] for s in specs}) != 22:
        raise ValueError("Expected 22 uniquely identified storyboard slides.")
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
        page.header("2.2" if index == 1 else "2.2.1" if index <= 6 else
                    "2.2.2" if index <= 14 else "2.2.3")
        getattr(page, spec["kind"])(spec["copy"])
        links = "\n".join(LINKS[key] for key in spec["source"].split(",") if key in LINKS)
        notes = f"{spec['id']}\n{spec['question']}\n{spec['transition']}\n来源 {spec['source']}\n{links}"
        if spec["id"] == "S22-016":
            notes += "\n完整 MoSCoW 的第四类为本次不做。大纲课堂展示前三类。"
        slide.notes_slide.notes_text_frame.text = notes
    for _ in range(original_count):
        slide_id = deck.slides._sldIdLst[0]
        deck.part.drop_rel(slide_id.rId)
        deck.slides._sldIdLst.remove(slide_id)
    normalize_theme(deck)
    verify_geometry(rows)
    pptx = out / "skeleton.pptx"
    deck.save(pptx)
    with args.manifest.open("w", newline="", encoding="utf-8") as file:
        writer = csv.writer(file)
        writer.writerow(FIELDS)
        writer.writerows(rows)
    png_dir = out / "png"
    render(pptx, out / "skeleton.pdf", png_dir, rows, out / "powerpoint_audit.json")
    contact_sheet(sorted(png_dir / f"{i:02d}_{s['id']}.png" for i, s in enumerate(specs, 1)),
                  out / "contact_sheet.png")


if __name__ == "__main__":
    main()
