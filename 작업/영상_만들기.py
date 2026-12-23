import sys, subprocess
from pathlib import Path
from playwright.sync_api import sync_playwright
import imageio_ffmpeg

ROOT = Path(__file__).resolve().parent.parent
HTML = ROOT / "작업" / "briefing.html"
STILL = ROOT / "작업" / "정지"
OUT = ROOT / "출시패키지" / "영상" / "브리핑.mp4"
FPS, DUR = 30, 60

mode = sys.argv[1] if len(sys.argv) > 1 else "still"

with sync_playwright() as p:
    br = p.chromium.launch(channel="msedge")
    pg = br.new_page(viewport={"width": 1280, "height": 720})
    pg.goto(HTML.as_uri())
    pg.wait_for_timeout(500)
    if mode == "still":
        STILL.mkdir(parents=True, exist_ok=True)
        times = [0.5, 4, 8, 14.5, 15.5, 19, 24, 29, 30.5, 36, 41, 44, 45.5, 50, 54, 58, 59.9]
        for t in times:
            pg.evaluate(f"draw({t})")
            pg.screenshot(path=str(STILL / f"t{t:05.1f}.png"))
        print("stills", len(times))
    else:
        OUT.parent.mkdir(parents=True, exist_ok=True)
        ff = imageio_ffmpeg.get_ffmpeg_exe()
        cmd = [ff, "-y", "-f", "image2pipe", "-framerate", str(FPS), "-vcodec", "png", "-i", "-",
               "-c:v", "libx264", "-pix_fmt", "yuv420p", "-r", str(FPS), "-movflags", "+faststart", str(OUT)]
        proc = subprocess.Popen(cmd, stdin=subprocess.PIPE, stderr=subprocess.DEVNULL)
        for i in range(FPS * DUR):
            pg.evaluate(f"draw({i / FPS})")
            proc.stdin.write(pg.screenshot())
        proc.stdin.close()
        proc.wait()
        print("done", OUT)
    br.close()
