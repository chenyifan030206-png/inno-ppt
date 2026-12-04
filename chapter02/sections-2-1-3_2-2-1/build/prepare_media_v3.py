"""Prepare the 14 fixed V3 media items from local inputs only."""
import argparse
import csv
import hashlib
import math
import re
import shutil
import subprocess
from pathlib import Path

import imageio_ffmpeg
from PIL import Image

SECTION = Path(__file__).resolve().parents[1]
DEFAULT_ASSETS = Path("assets_local/sections-2-1-3_2-2-1")
FIELDS = (
    "asset_id", "slide_id", "original_file", "asset_path", "source_url", "publisher",
    "permission", "original_resolution", "actual_crop", "sha256", "original_sha256",
    "video_time", "playback", "status", "notes",
)
# Bounds in the reference Poppler page raster (x0, y0, x1, y1, reference DPI).
# Cut at the PDF figure edge, keeping panel letters and any labels inside the figure.
TEA = {
    "IMG-B07-01": (2, 375, "1", 14, "1276x709", 400, (472, 957, 782, 1174, 120)),
    "IMG-B08-01": (3, 376, "2", 29, "1276x756", 400, (484, 62, 770, 290, 120)),
    "IMG-B09-01": (8, 381, "16", 117, "2048x619", 600, (109, 780, 727, 969, 120)),
    "IMG-B10-01": (8, 381, "15", 116, "1276x457", 400, (459, 402, 795, 541, 120)),
    "IMG-B10-02": (9, 382, "17", 132, "1276x299", 400, (40, 490, 375, 581, 120)),
}
HSE_CANDIDATE = {
    "IMG-A02-01": (75, "277x372", (594, 189, 753, 388, 100)),
    "IMG-A04-01": (74, "277x352", (594, 405, 752, 605, 100)),
}
PUBLISHERS = {
    "VIDEO-A04-01": "SchmalzMediaCenter",
    "VIDEO-B06-01": "MTTS Asia",
    "IMG-A02-01": "Health and Safety Executive",
    "IMG-A04-01": "Health and Safety Executive",
    "IMG-A08-01": "Core77 / Johansen",
    "IMG-B04-01": "Core77 / Johansen",
    "IMG-B04-02": "Core77 / Johansen",
    "IMG-B06-01": "MTTS Asia",
    "AI-A05-01": "作者任务书",
}
VIDEO_PREFIX = {"VIDEO-A04-01": "Vacuum Tube Lifter JumboFlex", "VIDEO-B06-01": "MTTS Firefly Phototherapy"}
MODE = {"READY", "MISSING", "PERMISSION_PENDING", "LINK_ONLY"}
CROP_INPUTS = {
    "HSE 2014 ed.2": "a8e7e085998156d08394ab9f4a9c6b80de808172ecd6ce5e95037527a279651e",
    "TEA 2025": "e388557b76868fad66e36719e968f6cd29edf54bf147ae86e6c7a79c2c7cbf0a",
}


def digest(path):
    with path.open("rb") as file:
        return hashlib.file_digest(file, "sha256").hexdigest()


def read_rows(path):
    with path.open(encoding="utf-8-sig", newline="") as file:
        return list(csv.DictReader(file))


def save_rows(path, fields, rows):
    with path.open("w", encoding="utf-8", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=fields, lineterminator="\n")
        writer.writeheader()
        writer.writerows(rows)


def find_local(directories, pattern):
    found = [item for directory in directories for item in directory.glob(pattern) if item.is_file()]
    if not found:
        return None
    if any(digest(item) != digest(found[0]) for item in found[1:]):
        raise ValueError(f"Multiple different local sources match {pattern}: {found}")
    return found[0]


def preserve(item, directory):
    target = directory / item.name
    if not target.exists() or digest(item) != digest(target):
        shutil.copy2(item, target)
    return target


def crop_pdf(source, target, page, dpi, bounds):
    x0, y0, x1, y1, reference = bounds
    factor = dpi / reference
    x, y = math.floor(x0 * factor), math.floor(y0 * factor)
    w, h = math.ceil(x1 * factor) - x, math.ceil(y1 * factor) - y
    subprocess.run(["pdftoppm", "-f", str(page), "-l", str(page), "-r", str(dpi),
                    "-x", str(x), "-y", str(y), "-W", str(w), "-H", str(h),
                    "-png", "-singlefile", str(source), str(target.with_suffix(""))], check=True)
    actual = "x/y/w/h=" + "/".join(f"{v*72/dpi:.2f}" for v in (x, y, w, h)) + " pt（左上原点）"
    return f"{actual}；{w}x{h} px / {dpi} dpi"


def video_details(path):
    exe = imageio_ffmpeg.get_ffmpeg_exe()
    # The probe intentionally has no output target.
    report = subprocess.run([exe, "-hide_banner", "-i", str(path)], capture_output=True,
                            text=True, encoding="utf-8", errors="replace").stderr
    video = re.search(r"Video:\s*(\w+)[^\n]*?\b(\d{2,5}x\d{2,5})\b[^\n]*?\b([\d.]+) fps", report)
    audio = re.search(r"Audio:\s*(\w+)", report)
    duration = re.search(r"Duration:\s*(\d{2}:\d{2}:\d{2}\.\d+)", report)
    if not (video and audio and duration):
        raise ValueError(f"Could not read local video metadata for {path.name}")
    return video[2], duration[1], f"{video[1]}/{audio[1]}，{video[3]} fps"


def image_size(path):
    with Image.open(path) as image:
        return f"{image.width}x{image.height}"


def prepare(assets, resources, decisions):
    originals = assets / "originals"
    preflight = assets / "preflight"
    originals.mkdir(parents=True, exist_ok=True)
    preflight.mkdir(exist_ok=True)
    search = (resources, resources.parent, originals)
    hse = find_local((resources, originals), "hsg196.pdf")
    tea = find_local(search, "自走式大宗茶蓬面仿形采茶机关键装置设计与试验.pdf")
    for edition, source in (("HSE 2014 ed.2", hse), ("TEA 2025", tea)):
        if source and digest(source) != CROP_INPUTS[edition]:
            raise ValueError(f"Recheck page and crop coordinates for this different {edition} PDF: {source}")
    approval = {r["asset_id"]: r["permission"].strip() for r in read_rows(decisions)} if decisions else {}
    if any(not rule for rule in approval.values()):
        raise ValueError("An approval entry must identify the permission evidence")
    rows = []
    for request in read_rows(SECTION / "asset_requests.csv"):
        aid = request["asset_id"]
        row = dict.fromkeys(FIELDS, "")
        row.update(asset_id=aid, slide_id=request["slide_id"], source_url=request["source_url"],
                   publisher=PUBLISHERS.get(aid, "农业机械学报 / 郇晓龙等"),
                   permission="未取得该素材的复用许可凭据", status="MISSING")
        target = None
        original = None
        if aid in HSE_CANDIDATE:
            row["notes"] = "要求初版 PDF 第21页。现有二版第21页为 Case 7，Case 5 在二版第19页。待作者确认版次和照片权利。"
            if hse:
                original = preserve(hse, originals)
                target = preflight / f"{aid}-hse-ed2-candidate.png"
                obj, dims, bounds = HSE_CANDIDATE[aid]
                row["original_resolution"] = dims
                row["actual_crop"] = f"二版 PDF p19，照片对象 {obj}，" + crop_pdf(original, target, 19, 176, bounds)
                row["permission"] = "二版 PDF 标注 Crown copyright；HSE 的 OGL 排除第三方图片，单图权属待确认"
        elif aid in TEA:
            if tea:
                original = preserve(tea, originals)
                target = assets / f"{aid}.png"
                page, printed, figure, obj, dims, dpi, bounds = TEA[aid]
                row.update(original_resolution=dims, status="PERMISSION_PENDING",
                           actual_crop=f"PDF p{page}／印刷{printed}，图{figure}，对象 {obj}，"
                                       + crop_pdf(original, target, page, dpi, bounds))
                if aid == "IMG-B08-01":
                    row["notes"] = "保留部件编号1–14；完整部件图例见原论文第376页。"
        elif aid in VIDEO_PREFIX:
            candidate = find_local(search, f"{VIDEO_PREFIX[aid]}*.mp4")
            if candidate:
                original = preserve(candidate, originals)
                target = assets / f"{aid}.mp4"
                preserve_video = not target.exists() or digest(target) != digest(original)
                if preserve_video:
                    shutil.copy2(original, target)
                dims, duration, codecs = video_details(original)
                row.update(original_resolution=dims, video_time=f"全长 {duration}；未指定片段",
                           notes=f"本地 MP4 已核对发布方元数据，{codecs}。任务书指定播放链接。")
            row.update(status="LINK_ONLY", playback="官方网络链接，需联网；本地 MP4 未获离线嵌入许可",
                       permission="仅使用指向公开视频的超链接")
        else:
            file_name = request["source_url"].rsplit("/", 1)[-1] if aid != "AI-A05-01" else f"{aid}.*"
            candidate = find_local(search, file_name)
            if candidate:
                original = preserve(candidate, originals)
                target = assets / f"{aid}{candidate.suffix.lower()}"
                if candidate != target:
                    shutil.copy2(original, target)
                row.update(original_resolution=image_size(target), status="PERMISSION_PENDING",
                           actual_crop="整图，保持原始像素")
            elif aid == "AI-A05-01":
                row["notes"] = "未找到指定 AI 示意图；三张轨道车辆实景照片不符合资产定义。"
        if aid in approval and aid not in HSE_CANDIDATE:
            if not original:
                raise ValueError(f"{aid} has permission but the input is absent")
            row.update(status="READY", permission=approval[aid])
            if aid in VIDEO_PREFIX:
                row["playback"] = "获准内嵌本地 MP4；单击播放，离线可用性待幻灯片实测"
        if original:
            row.update(original_file=original.name, original_sha256=digest(original))
        if target:
            row.update(asset_path=target.relative_to(assets).as_posix(), sha256=digest(target))
        rows.append(row)
    if set(approval) - {row["asset_id"] for row in rows} or set(approval) & HSE_CANDIDATE.keys():
        raise ValueError("Unexpected approval ID, or HSE edition change still requires author review")
    assert len(rows) == 14 and {row["status"] for row in rows} <= MODE
    save_rows(assets / "asset_ready.csv", FIELDS, rows)
    return rows


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--resource", required=True, type=Path)
    parser.add_argument("--assets", default=DEFAULT_ASSETS, type=Path)
    parser.add_argument("--permissions", type=Path,
                        help="Local CSV with asset_id,permission and confirmed evidence for each approved item")
    args = parser.parse_args()
    prepare(args.assets, args.resource, args.permissions)
