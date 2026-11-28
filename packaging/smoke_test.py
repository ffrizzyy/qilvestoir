import io
import json
import os
from pathlib import Path
import subprocess
import sys
import time
import urllib.request

from PIL import Image, ImageDraw, ImageFont


root = Path(__file__).resolve().parent.parent
if sys.platform == "win32":
    executable = root / "dist" / "Qilvestoir.exe"
else:
    executable = root / "dist" / "Qilvestoir.app" / "Contents" / "MacOS" / "Qilvestoir"

env = os.environ.copy()
env["PORT"] = "8766"
process = subprocess.Popen(
    [str(executable)],
    cwd=root,
    env=env,
    stdout=subprocess.DEVNULL,
    stderr=subprocess.DEVNULL,
)

try:
    for _ in range(60):
        try:
            with urllib.request.urlopen("http://127.0.0.1:8766/", timeout=1) as response:
                if response.status == 200:
                    break
        except OSError:
            time.sleep(1)
    else:
        raise RuntimeError("Packaged app did not start")

    image = Image.new("RGB", (900, 280), "white")
    draw = ImageDraw.Draw(image)
    font = ImageFont.load_default(size=64)
    draw.text((40, 35), "Coffee 4.50", font=font, fill="black")
    draw.text((40, 145), "Book 12.00", font=font, fill="black")
    buffer = io.BytesIO()
    image.save(buffer, format="PNG")

    request = urllib.request.Request(
        "http://127.0.0.1:8766/api/convert",
        data=buffer.getvalue(),
        headers={"Content-Type": "image/png", "X-Filename": "smoke.png"},
        method="POST",
    )
    with urllib.request.urlopen(request, timeout=180) as response:
        payload = json.load(response)
    if "OCR" not in payload.get("method", ""):
        raise RuntimeError(f"Bundled OCR was not used: {payload}")
    print("Packaged startup and OCR smoke test passed")
finally:
    if sys.platform == "win32":
        subprocess.run(
            ["taskkill", "/F", "/T", "/PID", str(process.pid)],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            check=False,
        )
    elif process.poll() is None:
        process.terminate()
        try:
            process.wait(timeout=10)
        except subprocess.TimeoutExpired:
            process.kill()
