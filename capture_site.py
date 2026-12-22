import os
import shutil
import subprocess
import tempfile

CHROME = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
SITE = os.path.abspath("abhishek_resume_website")
SHOTS = os.path.join(SITE, "screenshots")
TMP = os.path.join(SITE, "_tmp_render")
PROFILE = os.path.join(tempfile.gettempdir(), "chrome_abhishek_site")

os.makedirs(SHOTS, exist_ok=True)
if os.path.exists(TMP):
    shutil.rmtree(TMP)
shutil.copytree(os.path.join(SITE, "css"), os.path.join(TMP, "css"))
shutil.copytree(os.path.join(SITE, "js"), os.path.join(TMP, "js"))

for name in ["index.html", "resume.html", "contact.html"]:
    with open(os.path.join(SITE, name), "r", encoding="utf-8") as f:
        html = f.read()
    html = html.replace('<script src="https://code.jquery.com/jquery-3.7.1.min.js"></script>', "")
    with open(os.path.join(TMP, name), "w", encoding="utf-8") as f:
        f.write(html)


def capture(page, out_png, w, h):
    url = "file:///" + os.path.join(TMP, page).replace("\\", "/")
    out = os.path.join(SHOTS, out_png)
    if os.path.exists(out):
        os.remove(out)
    cmd = [
        CHROME,
        "--headless=new",
        "--disable-gpu",
        "--no-sandbox",
        "--hide-scrollbars",
        f"--user-data-dir={PROFILE}",
        f"--window-size={w},{h}",
        f"--screenshot={out}",
        url,
    ]
    res = subprocess.run(cmd, capture_output=True, text=True)
    ok = os.path.exists(out) and os.path.getsize(out) > 0
    print(f"[{'OK' if ok else 'FAIL'}] {out_png} ({os.path.getsize(out) if ok else 0} bytes)")
    if not ok:
        print(res.stderr[-400:])


capture("index.html", "01_home.png", 1280, 720)
capture("resume.html", "02_resume_top.png", 1280, 820)
capture("resume.html", "02_resume_full.png", 1120, 1960)
capture("contact.html", "03_contact.png", 1280, 700)

shutil.rmtree(TMP, ignore_errors=True)
print("Done!")
