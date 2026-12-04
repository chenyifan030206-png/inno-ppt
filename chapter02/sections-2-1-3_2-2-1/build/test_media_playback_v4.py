"""Exercise embedded video playback and return behavior in desktop PowerPoint."""
import argparse
import ctypes
import json
import shutil
import tempfile
import time
from pathlib import Path

import win32api
import win32com.client
import win32con
import win32gui
import win32process
from PIL import ImageChops, ImageGrab, ImageStat

from build_media_v3 import DECK


def audio_peak(pid):
    from pycaw.pycaw import AudioUtilities, IAudioMeterInformation

    peaks = [session._ctl.QueryInterface(IAudioMeterInformation).GetPeakValue()
             for session in AudioUtilities.GetAllSessions() if session.ProcessId == pid]
    return max(peaks, default=0.0)


def fullscreen_window():
    windows = []
    win32gui.EnumWindows(lambda handle, accum: accum.append(handle), windows)
    return next(h for h in windows if win32gui.IsWindowVisible(h)
                and win32gui.GetClassName(h) == "screenClass")


def screen_area(hwnd):
    x0,y0,x1,y1 = win32gui.GetClientRect(hwnd)
    return (*win32gui.ClientToScreen(hwnd, (x0,y0)), *win32gui.ClientToScreen(hwnd, (x1,y1)))


def click(x,y):
    assert ctypes.windll.user32.SetPhysicalCursorPos(x,y)
    time.sleep(.35)
    win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, 0,0,0,0)
    time.sleep(.07)
    win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, 0,0,0,0)


def media_shortcut(modifier=win32con.VK_MENU,key=ord("P")):
    win32api.keybd_event(modifier,0,0,0)
    time.sleep(.12)
    win32api.keybd_event(key,0,0,0)
    time.sleep(.07)
    win32api.keybd_event(key,0,win32con.KEYEVENTF_KEYUP,0)
    win32api.keybd_event(modifier,0,win32con.KEYEVENTF_KEYUP,0)


def region_delta(im1,im2):
    # No video occupies the right-hand panel of either page in slide layout.
    w,h = im1.size
    region = (round(w*.67),round(h*.10),round(w*.94),round(h*.66))
    diff = ImageChops.difference(im1.crop(region),im2.crop(region))
    return round(sum(ImageStat.Stat(diff).mean)/3,3)


def test_video(view, page, screen_dir):
    time.sleep(.7)
    slide = view.Slide
    assert slide.SlideIndex == page
    movie = next(s for s in slide.Shapes if s.Type == 16)
    assert movie.MediaFormat.IsEmbedded and not movie.MediaFormat.IsLinked
    length = int(movie.MediaFormat.Length)
    window = fullscreen_window()
    _,pid = win32process.GetWindowThreadProcessId(window)
    x0,y0,x1,y1 = screen_area(window)
    box = (x0,y0,x1,y1)
    sx = min((x1-x0)/960,(y1-y0)/540)
    x = round((x0+x1)/2 + (movie.Left+movie.Width/2-480)*sx)
    y = round((y0+y1)/2 + (movie.Top+movie.Height/2-270)*sx)
    before = ImageGrab.grab(box)
    before.save(screen_dir/f"P{page:02}-before.png")
    win32gui.SetForegroundWindow(window)
    player = view.Player(movie.Id)
    launch = "click" if page == 4 else "Alt+P"
    if page == 4:
        click(x,y)
    else:
        media_shortcut()
    time.sleep(.25)
    assert view.Slide.SlideIndex == page, (page,view.Slide.SlideIndex,box,(x,y),before.size)
    limit = time.monotonic()+8
    retry = time.monotonic()+2.5 if page==16 else float("inf")
    while player.State != 0 and time.monotonic() < limit:
        if time.monotonic() >= retry:
            media_shortcut(win32con.VK_CONTROL,win32con.VK_SPACE)
            launch = "Ctrl+Space"
            retry = float("inf")
        time.sleep(.17)
    if page == 16 and player.State != 0:
        launch = "PowerPoint Player.Play"
        player.Play()
        time.sleep(.85)
    assert player.State == 0, f"P{page:02} did not start playback"
    start = player.CurrentPosition
    # The same embedded files have audible sections at these representative offsets.
    player.CurrentPosition = 76000 if page == 4 else 46000
    peak = 0.
    for _ in range(12):
        time.sleep(.22)
        peak = max(peak,audio_peak(pid))
    after_seek = int(player.CurrentPosition)
    active = ImageGrab.grab(box)
    active.save(screen_dir/f"P{page:02}-playing-fullscreen.png")
    playback_delta = region_delta(before,active)
    assert playback_delta > 15, f"P{page:02} slide's right panel stayed visible while playing"
    assert after_seek > (77000 if page == 4 else 47000), f"P{page:02} playback did not advance"
    player.CurrentPosition = length-2000
    limit = time.monotonic()+7
    while player.State == 0 and time.monotonic() < limit:
        time.sleep(.16)
    time.sleep(.4)
    returned = ImageGrab.grab(box)
    returned.save(screen_dir/f"P{page:02}-returned.png")
    return_delta = region_delta(before,returned)
    assert player.State in {1,2} and view.Slide.SlideIndex == page and return_delta < 1, (
        player.State,view.Slide.SlideIndex,return_delta)
    return dict(page=page, launch=launch,
                embedded=True, linked=False, duration_ms=length, start_ms=start,
                advancing_position_ms=after_seek, powerpnt_audio_session_peak=round(peak,5),
                fullscreen_panel_delta=playback_delta, return_panel_delta=return_delta,
                returned_to_page=page, display_px=(x1-x0,y1-y0))


def main():
    ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--out", required=True, type=Path)
    p.add_argument("--page", type=int, choices=(4,16))
    args=p.parse_args()
    out = args.out.resolve()
    screen_dir = out / "playback_qa"
    screen_dir.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="inno-v4-") as temporary:
        copied = Path(temporary) / f"{DECK}.pptx"
        shutil.copy2(out / f"{DECK}.pptx",copied)
        app = win32com.client.Dispatch("PowerPoint.Application")
        deck = app.Presentations.Open(str(copied), -1, 0, -1)
        cursor = win32api.GetCursorPos()
        try:
            deck.SlideShowSettings.ShowType = 1
            deck.SlideShowSettings.RangeType = 2
            results = []
            for page in ((args.page,) if args.page else (4,16)):
                deck.SlideShowSettings.StartingSlide = page
                deck.SlideShowSettings.EndingSlide = page+1
                show = deck.SlideShowSettings.Run()
                try:
                    result = test_video(show.View,page,screen_dir)
                    print(result,flush=True)
                    results.append(result)
                finally:
                    show.View.Exit()
        finally:
            deck.Saved = True
            deck.Close()
            win32api.SetCursorPos(cursor)
    report=f"playback-P{args.page:02}.json" if args.page else "playback.json"
    (screen_dir/report).write_text(json.dumps(results,indent=2),encoding="utf-8")
    print(json.dumps(results,indent=2))
    assert all(r["page"]!=16 or r["powerpnt_audio_session_peak"]>0 for r in results), (
        "MTTS audio session peak not confirmed")


if __name__ == "__main__":
    main()
