"""Build and verify the private V4 media deck from the frozen V3 PowerPoint."""
import argparse
import hashlib
import re
import shutil
import subprocess
from pathlib import Path

import imageio_ffmpeg
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Pt
from pypdf import PdfReader

from build_media_v3 import ADJUSTMENT_FIELDS, DECK, DISPLAY_FIELDS, fit, rectangle, set_sole_text
from build_production import ROOT, manuscript, quotations, write_csv
from powerpoint import BLUE, FIELDS, contact_sheet, format_text, render, rgb
from prepare_media_v3 import DEFAULT_ASSETS, FIELDS as ASSET_FIELDS, digest, read_rows, save_rows
from verify_production import audit_geometry, compact, sig

BASELINE_HASH = "905a504f89cd29356f5ad0a52b30ced5659272624ed1ddb56650c4cb25e59a20"
HSE = "HSE, Moving food and drink, HSG196, 2nd ed., 2014, Case 5, p.19"
HSE_PAGE = "https://www.hse.gov.uk/pubns/priced/hsg196.pdf#page=19"
HSE_PHOTOS = {"IMG-A02-01": "上图｜人工从托盘取料", "IMG-A04-01": "下图｜真空助力"}
SOURCE_TEXT = {
    "S213-002-22": HSE,
    "S213-003-21": HSE,
    "S213-004-19": HSE + "；Schmalz演示",
    "S213-009-13": HSE + "；Jin等 2025；Johansen 2017",
    "S221-002-27": HSE + "；需求转译为课程分析",
    "S221-003-26": HSE + "；节拍为课程条件性推导",
}
POSTER_TIME = {"VIDEO-A04-01": 75, "VIDEO-B06-01": 45}
POLICY = {"CLASSROOM_ONLY", "READY"}
SCHEMATIC = "AI-A05-01"
P04_SOURCE = "S213-004-19"
P04_SOURCE_RECT = (448,438,444,18)
LABELS = ("顶部布线", "侧墙安装", "座椅安装", "作业高度与可达范围")
LEDGER_FIELDS = (*ASSET_FIELDS, "media_type", "provenance", "use_basis",
                 "rightsholder_license", "public_distribution", "poster_time_s", "poster_sha256")


def prepare(assets, decisions_path):
    approved = {r["asset_id"]: r for r in read_rows(decisions_path)} if decisions_path else {}
    current = read_rows(assets / "asset_ready.csv")
    legal_ids = {r["asset_id"] for r in current} - {SCHEMATIC}
    if (unknown := approved.keys() - legal_ids):
        raise ValueError(f"Unexpected approval for {unknown}")
    prepared = assets / "media-v4"
    prepared.mkdir(parents=True, exist_ok=True)
    for row in current:
        row.update(dict.fromkeys(LEDGER_FIELDS[len(ASSET_FIELDS):], ""))
        aid = row["asset_id"]
        approval = approved.get(aid)
        row["public_distribution"] = "未授权公开发行"
        row["rightsholder_license"] = "未取得或记录单独许可"
        if aid == SCHEMATIC:
            row.update(status="NATIVE_SCHEMATIC", media_type="NATIVE_SCHEMATIC",
                       publisher="本课程课件", permission="原创原生 PowerPoint 图形",
                       provenance="原创教学示意，按作者给定坐标绘制；非 AI 照片、非原研究现场",
                       use_basis="作者决定采用原创可编辑图形", rightsholder_license="本轮原创；无第三方图像",
                       actual_crop="保留原槽 x470/y177/w310/h232.5 pt",
                       notes="保留 AI-A05-01 作为稳定追踪 ID。")
            continue
        path = assets / row["asset_path"] if row["asset_path"] else None
        if path and digest(path) != row["sha256"]:
            raise ValueError(f"Local source bytes differ for {aid}")
        if aid in HSE_PHOTOS:
            row.update(source_url=HSE_PAGE, provenance=f"{HSE}；{HSE_PHOTOS[aid]}",
                       notes="作者批准采用二版；保持照片原色和内容。HSE OGL 不自动覆盖第三方照片。")
        elif aid.startswith("IMG-"):
            row["provenance"] = row["actual_crop"]
        if approval:
            status = approval["status"].strip()
            basis = approval["use_basis"].strip()
            if not (status in POLICY and basis and path):
                raise ValueError(f"Use basis or exact source file missing for {aid}")
            row.update(status=status, permission="校内课堂限定" if status == "CLASSROOM_ONLY" else "按所列许可范围",
                       use_basis=basis)
            if status == "READY":
                row["rightsholder_license"] = approval["rightsholder_license"].strip()
                if not row["rightsholder_license"]:
                    raise ValueError(f"READY requires a specific rightsholder permission for {aid}")
            if aid in HSE_PHOTOS:
                copied = prepared / f"{aid}.png"
                shutil.copy2(path, copied)
                row["asset_path"] = copied.relative_to(assets).as_posix()
        elif aid in HSE_PHOTOS and path:
            row.update(status="PERMISSION_PENDING", permission="版次已确认，课堂使用依据待确认")
        if aid.startswith("IMG-"):
            row["media_type"] = "IMAGE"
        else:
            row.update(media_type="EMBEDDED_VIDEO" if approval else "LINK_ONLY",
                       provenance="与官方链接标题、发布方一致的本地 MP4")
            if approval:
                time = POSTER_TIME[aid]
                poster = prepared / f"{aid}-poster.png"
                subprocess.run([imageio_ffmpeg.get_ffmpeg_exe(), "-v", "error", "-y",
                                "-ss", str(time), "-i", str(path), "-frames:v", "1", str(poster)],
                               check=True)
                launch = "点击视频封面" if aid == "VIDEO-A04-01" else "放映时按 Alt+P"
                row.update(playback=f"PPTX 内嵌 MP4；{launch}全屏播放，结束后回到原页；官方链接留备注",
                           notes=row["notes"].split("。")[0] + "。全片内嵌，保留源音轨；官方链接保留。",
                           poster_time_s=time, poster_sha256=digest(poster))
    save_rows(prepared / "asset_ready.csv", LEDGER_FIELDS, current)
    return {row["asset_id"]:row for row in current}


def native_diagram(slide, original):
    base_x, base_y, w, h = rectangle(original)
    group = slide.shapes.add_group_shape()
    shapes = group.shapes
    dark, grey, pale, trim, orange = "143758", "566473", "E8F3FF", "AAB7C5", "B36529"

    def rect(x, y, width, height, fill, stroke=None, kind=MSO_SHAPE.RECTANGLE):
        shape = shapes.add_shape(kind, *map(Pt, (base_x+x, base_y+y, width, height)))
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(fill)
        if stroke:
            shape.line.color.rgb = rgb(stroke)
            shape.line.width = Pt(1)
        else:
            shape.line.fill.background()
        return shape

    def line(x0, y0, x1, y1, color, weight):
        shape = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(Pt, (base_x+x0, base_y+y0, base_x+x1, base_y+y1)))
        shape.line.color.rgb = rgb(color)
        shape.line.width = Pt(weight)
        return shape

    def text(label, x, y, width, height):
        shape = shapes.add_textbox(*map(Pt, (base_x+x, base_y+y, width, height)))
        format_text(shape.text_frame, label, 16, PP_ALIGN.LEFT, dark)

    rect(0, 0, w, h, "FFFFFF")
    rect(14, 31, 282, 165, "F5F7FA")
    for x0,y0,x1,y1 in ((14,196,14,46),(14,46,29,31),(29,31,281,31),
                         (281,31,296,46),(296,46,296,196)):
        line(x0,y0,x1,y1,dark,1.6)
    line(14,196,296,196,grey,2)
    for x0,x1 in ((45,115),(121,190),(196,263)):
        line(x0,55,x1,55,BLUE,2)
    for x in (118,193):
        rect(x-2.8,52.2,5.6,5.6,"FFFFFF",BLUE,MSO_SHAPE.OVAL)
    rect(28,80,72,86,pale,trim)
    rect(211,80,72,86,pale,trim)
    # The sidewall labels straddle their authored anchors without covering the panels.
    text(LABELS[0],15,5,126,23)
    text(LABELS[1],18,57,97,23)
    text(LABELS[2],221,96,72,23)
    text(LABELS[3],15,205,280,25)
    rect(220,153,52,12,"849CB6",dark)
    rect(264,123,8,30,"849CB6",dark)
    line(237,165,237,192,grey,2.6)
    line(222,194,253,194,grey,2)
    rect(144,97,22,22,dark,None,MSO_SHAPE.OVAL)
    line(155,124,155,156,dark,3.5)
    line(155,124,183,119,dark,3.5)
    line(155,124,139,150,dark,3.5)
    line(155,156,144,195,dark,3.5)
    line(155,156,170,195,dark,3.5)
    rect(103,177,37,4,orange)
    line(106,181,106,195,grey,2.5)
    line(137,181,137,195,grey,2.5)
    group.name = original.name
    group._element.xpath("./p:nvGrpSpPr/p:cNvPr")[0].set("descr", SCHEMATIC)
    return group


def revise_notes(note, slide_id):
    paragraphs = note.split("\n")
    for i, text in enumerate(paragraphs):
        if text.startswith("https://manuals.plus/"):
            paragraphs[i] = HSE_PAGE
        elif "初版第21页上图" in text:
            paragraphs[i] = text.replace("初版第21页上图", "2014年第二版第19页Case 5上图")
    if slide_id in {key.rsplit("-", 1)[0] for key in SOURCE_TEXT} | {"S221-011"}:
        paragraphs.append(HSE)
    if slide_id == "S213-004":
        paragraphs.append("放映时点击视频封面播放 Schmalz 离线演示，原片为静音。静态备用讲解使用本页 HSE 二版图和原正文。")
    if slide_id == "S221-006":
        paragraphs.append("放映时按 Alt+P 播放 MTTS 离线演示。静态备用讲解使用本页 MTTS 编号整机图及原正文。")
    return "\n".join(paragraphs)


def revise_sources(deck, rows):
    adjustments = []
    for slide in deck.slides:
        for shape in slide.shapes:
            if shape.name in SOURCE_TEXT:
                set_sole_text(shape, shape.text, SOURCE_TEXT[shape.name])
            if shape.name == P04_SOURCE:
                before = rectangle(shape)
                shape.left, shape.top, shape.width, shape.height = map(Pt, P04_SOURCE_RECT)
                index = next(i for i,r in enumerate(rows) if r[1] == P04_SOURCE)
                row = rows[index]
                rows[index] = (*row[:3], *P04_SOURCE_RECT, *row[7:])
                adjustments.append((slide.name,shape.name,before,P04_SOURCE_RECT,
                                    "在下方空白处向左扩展，保留完整二版引文和原字号"))
        frame = slide.notes_slide.notes_text_frame
        new_note = revise_notes(frame.text, slide.name)
        if new_note != frame.text:
            frame.text = new_note
    return adjustments


def enable_click_fullscreen(slide, movie):
    # Mirror the interactive sequence created by PowerPoint's AddMediaObject2.
    shape_id = movie.shape_id
    target = f'<p:tgtEl><p:spTgt spid="{shape_id}"/></p:tgtEl>'
    click = f'<p:cond evt="onClick" delay="0">{target}</p:cond>'
    start = '<p:stCondLst><p:cond delay="0"/></p:stCondLst>'
    timing = slide._element.xpath("./p:timing//p:video")[0]
    timing.set("fullScrn", "1")
    timing.xpath(".//p:cTn")[0].set("id", "7")
    sequence = parse_xml(f'''
      <p:seq {nsdecls("p")} concurrent="1" nextAc="seek">
        <p:cTn id="2" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq">
          <p:stCondLst>{click}</p:stCondLst>
          <p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync>
          <p:childTnLst><p:par><p:cTn id="3" fill="hold">{start}
            <p:childTnLst><p:par><p:cTn id="4" fill="hold">{start}
              <p:childTnLst><p:par>
                <p:cTn id="5" presetID="2" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="clickEffect">
                  {start}<p:childTnLst><p:cmd type="call" cmd="togglePause">
                    <p:cBhvr><p:cTn id="6" dur="1" fill="hold"/>{target}</p:cBhvr>
                  </p:cmd></p:childTnLst>
                </p:cTn>
              </p:par></p:childTnLst>
            </p:cTn></p:par></p:childTnLst>
          </p:cTn></p:par></p:childTnLst>
        </p:cTn>
        <p:nextCondLst>{click}</p:nextCondLst>
      </p:seq>''')
    timing.addprevious(sequence)


def integrate(deck, rows, assets, ledger):
    locations = {r[9]: i for i, r in enumerate(rows) if r[9]}
    slides = {slide.name: slide for slide in deck.slides}
    displays = []
    amendments = []
    for request in read_rows(ROOT / "asset_requests.csv"):
        aid, sid = request["asset_id"], request["slide_id"]
        entry = ledger[aid]
        location = locations[aid]
        row = rows[location]
        slide = slides[sid]
        former = next(shape for shape in slide.shapes if shape.name == row[1])
        slot = rectangle(former)
        assert slot == tuple(float(request[f"{k}_pt"]) for k in ("x","y","w","h"))
        state = entry["status"]
        display = ("",)*4
        result = None
        if state == "NATIVE_SCHEMATIC":
            result = native_diagram(slide, former)
            role, style = "schematic", "原创可编辑图形组"
            amendments.append((sid, former.name + "/侧墙安装", (18,67), (18,57),
                               "标签避开面板上边缘，坐标相对于原槽"))
            amendments.append((sid, former.name + "/顶部布线", (15,8), (15,5),
                               "标签与车体顶部保留空隙，坐标相对于原槽"))
            amendments.append((sid, former.name + "/座椅安装", (211,168), (221,96),
                               "将标签置于座椅上方，避开底座竖线；坐标相对于原槽"))
        elif state in POLICY:
            path = assets / entry["asset_path"]
            if entry["media_type"] == "IMAGE":
                with Image.open(path) as image:
                    fitted = fit(slot, *image.size)
                result = slide.shapes.add_picture(str(path), *map(Pt, fitted))
                role, style = "picture", "原色等比完整显示"
            else:
                poster = assets / "media-v4" / f"{aid}-poster.png"
                with Image.open(poster) as still:
                    assert still.width * 9 == still.height * 16
                result = slide.shapes.add_movie(str(path), *map(Pt, slot), str(poster), "video/mp4")
                enable_click_fullscreen(slide, result)
                role, style = "video", "本地嵌入 MP4／全屏"
        elif state == "LINK_ONLY":
            display = slot
        if result is not None:
            result.name = former.name
            result._element.xpath(".//p:cNvPr")[0].set("descr", aid)
            former._element.addprevious(result._element)
            former._element.getparent().remove(former._element)
            display = rectangle(result)
            rows[location] = (*row[:2], role, *display, "pt", style, aid, entry["provenance"])
            if slot != display:
                amendments.append((sid, result.name, slot, display, "等比居中保留整幅图件"))
        displays.append((sid, aid, state, *slot, *display, entry["playback"]))
    return displays, amendments


def verify(before, current, rows, ledger, out):
    specs, _ = manuscript()
    pdf_path = out / f"{DECK}.pdf"
    pdf = PdfReader(pdf_path)
    pdf_text = subprocess.check_output(["pdftotext", "-enc", "UTF-8", str(pdf_path), "-"]).decode().split("\f")
    assert len(before.slides) == len(current.slides) == len(pdf.pages) == 21
    assert (before.slide_width,before.slide_height) == (current.slide_width,current.slide_height)
    media = {(r[0],r[1]):r[9] for r in rows if r[9]}
    picture_count = movie_count = native_count = quote_count = 0
    for i, (old, new, spec) in enumerate(zip(before.slides,current.slides,specs),1):
        assert old.name == new.name == spec["id"]
        assert compact(spec["title"]) in compact(pdf_text[i-1])
        assert len(old.shapes) == len(new.shapes)
        assert sig(old.slide_layout._element) == sig(new.slide_layout._element)
        assert sig(old.slide_layout.slide_master._element) == sig(new.slide_layout.slide_master._element)
        assert new.notes_slide.notes_text_frame.text == revise_notes(old.notes_slide.notes_text_frame.text,new.name)
        for original, result in zip(old.shapes,new.shapes):
            assert original.name == result.name
            key = (new.name,result.name)
            entry = ledger[media[key]] if key in media else None
            if entry and entry["status"] == "NATIVE_SCHEMATIC":
                assert result.shape_type == MSO_SHAPE_TYPE.GROUP and rectangle(result) == rectangle(original)
                assert len(result.shapes) >= 24
                assert tuple(a.text for a in result.shapes if a.shape_type == MSO_SHAPE_TYPE.TEXT_BOX) == LABELS
                for a in result.shapes:
                    x,y,w,h = rectangle(a)
                    sx,sy,sw,sh = rectangle(result)
                    assert x >= sx and y >= sy and x+w <= sx+sw+.002 and y+h <= sy+sh+.002
                for color in result._element.xpath(".//a:srgbClr/@val"):
                    r,g,b=bytes.fromhex(color)
                    assert g <= max(r,b), color
                native_count += 1
                continue
            if entry and entry["status"] in POLICY:
                if entry["media_type"] == "IMAGE":
                    assert result.shape_type == MSO_SHAPE_TYPE.PICTURE
                    assert all(getattr(result,f"crop_{side}") == 0 for side in ("left","top","right","bottom"))
                    assert abs(result.width/result.height - result.image.size[0]/result.image.size[1]) < .0001
                    assert hashlib.sha256(result.image.blob).hexdigest() == entry["sha256"]
                    goal = fit(rectangle(original),*result.image.size)
                    assert all(abs(x-y) <= .001 for x,y in zip(goal,rectangle(result)))
                    picture_count += 1
                else:
                    assert result.shape_type == MSO_SHAPE_TYPE.MEDIA and rectangle(result) == rectangle(original)
                    assert new._element.xpath("./p:timing//p:video/@fullScrn") == ["1"]
                    rel_id = result._element.xpath(".//a:videoFile/@r:link")[0]
                    rel = new.part.rels[rel_id]
                    assert not rel.is_external
                    assert rel.target_part.content_type == "video/mp4"
                    assert hashlib.sha256(rel.target_part.blob).hexdigest() == entry["sha256"]
                    movie_count += 1
                continue
            if result.name in SOURCE_TEXT:
                assert result.text == SOURCE_TEXT[result.name]
                set_sole_text(result,result.text,original.text)
            if result.name == P04_SOURCE:
                assert rectangle(result) == P04_SOURCE_RECT
                result.left, result.top, result.width, result.height = (
                    original.left, original.top, original.width, original.height)
            assert sig(original._element) == sig(result._element), key
        quote_count += len(quotations(spec["screen"]))
        with Image.open(out / "png" / f"{i:02}_{new.name}.png") as image:
            assert image.size == (1440,810)
            image.verify()
    assert quote_count == 172 and len(media) == 14 and native_count == 1
    assert picture_count == sum(r["media_type"]=="IMAGE" and r["status"] in POLICY for r in ledger.values())
    assert movie_count == sum(r["media_type"]=="EMBEDDED_VIDEO" for r in ledger.values())
    assert all("p.19" in compact(pdf_text[i-1]) and "p.21" not in compact(pdf_text[i-1])
               for i in (2,3,4,9,11,12))
    print(f"21 slides / {quote_count} baseline quotations / {picture_count} original images / "
          f"{movie_count} embedded MP4 / {native_count} editable schematic")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--baseline", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--assets", default=DEFAULT_ASSETS, type=Path)
    parser.add_argument("--permissions", type=Path)
    args = parser.parse_args()
    out = args.out.resolve()
    assert out.name == "media-v4" and out != args.baseline.resolve().parent
    assert digest(args.baseline) == BASELINE_HASH
    rows = [tuple(float(r[k]) if k in {"x","y","w","h"} else r[k] for k in FIELDS)
            for r in read_rows(ROOT / "media_layout_manifest.csv")]
    ledger = prepare(args.assets, args.permissions)
    deck = Presentation(args.baseline)
    source_adjustments = revise_sources(deck,rows)
    displayed, adjustments = integrate(deck,rows,args.assets,ledger)
    audit_geometry(rows)
    out.mkdir(parents=True,exist_ok=True)
    pptx = out / f"{DECK}.pptx"
    deck.save(pptx)
    write_csv(out / "media_layout_manifest.csv",FIELDS,rows)
    write_csv(out / "media_display.csv",DISPLAY_FIELDS,displayed)
    write_csv(out / "media_adjustments.csv",ADJUSTMENT_FIELDS,source_adjustments+adjustments)
    render(pptx,out / f"{DECK}.pdf",out / "png",rows,out / "powerpoint_audit.json",
           check_rendered_tables=True)
    specs,_ = manuscript()
    contact_sheet([out/"png"/f'{s["index"]:02d}_{s["id"]}.png' for s in specs],out/"contact_sheet.png")
    verify(Presentation(args.baseline),Presentation(pptx),rows,ledger,out)
    assert digest(args.baseline) == BASELINE_HASH


if __name__ == "__main__":
    main()
