import http.client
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
    executable = root / "dist" / "Qilvestoir" / "Qilvestoir.exe"
else:
    executable = root / "dist" / "Qilvestoir.app" / "Contents" / "MacOS" / "Qilvestoir"

env = os.environ.copy()
env["PORT"] = "8766"
env["QILVESTOIR_NO_BROWSER"] = "1"


def start_app():
    process = subprocess.Popen(
        [str(executable)],
        cwd=root,
        env=env,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    for _ in range(60):
        if process.poll() is not None:
            break
        try:
            with urllib.request.urlopen("http://127.0.0.1:8766/", timeout=1) as response:
                if response.status == 200:
                    return process
        except OSError:
            time.sleep(1)
    raise RuntimeError("Packaged app did not start")


process = start_app()
try:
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

    request = urllib.request.Request(
        "http://127.0.0.1:8766/api/quit",
        data=b"",
        headers={"X-Qilvestoir-Quit": "1"},
        method="POST",
    )
    with urllib.request.urlopen(request, timeout=5) as response:
        payload = json.load(response)
    if payload.get("stopping") is not True:
        raise RuntimeError(f"Packaged app did not accept Quit: {payload}")
    process.wait(timeout=15)

    process = start_app()
    connection = http.client.HTTPConnection("127.0.0.1", 8766, timeout=5)
    connection.request("GET", "/api/events")
    response = connection.getresponse()
    if response.status != 200:
        raise RuntimeError(f"Packaged tab connection failed: {response.status}")
    response.close()
    connection.close()
    process.wait(timeout=15)
    print("Packaged startup, OCR, Quit, and tab-close smoke tests passed")
finally:
    if process.poll() is None:
        if sys.platform == "win32":
            subprocess.run(
                ["taskkill", "/F", "/T", "/PID", str(process.pid)],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                check=False,
            )
        else:
            process.terminate()
            try:
                process.wait(timeout=10)
            except subprocess.TimeoutExpired:
                process.kill()
