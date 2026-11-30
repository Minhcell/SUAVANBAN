"""Tạo bản web offline (PWA) từ app/www vào dist-web/. Dùng trong GitHub Actions."""
import os, shutil, sys, json
ver = sys.argv[1] if len(sys.argv) > 1 else "dev"
if os.path.exists("dist-web"): shutil.rmtree("dist-web")
shutil.copytree("app/www", "dist-web")
for f in os.listdir("web"):
    s = os.path.join("web", f)
    (shutil.copytree if os.path.isdir(s) else shutil.copy)(s, os.path.join("dist-web", f))
p = "dist-web/index.html"
html = open(p, encoding="utf-8").read()
head = """<link rel="manifest" href="manifest.webmanifest">
<meta name="theme-color" content="#1f5fbf">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
<meta name="apple-mobile-web-app-title" content="Sửa Văn Bản">
<link rel="apple-touch-icon" href="icons/apple-touch-icon.png">"""
reg = """<script>window.SVB_VERSION = "web %s";
if ("serviceWorker" in navigator && /^https?:$/.test(location.protocol)) window.addEventListener("load", () => navigator.serviceWorker.register("sw.js").catch(() => {}));</script>""" % ver
assert "<!--PWA-HEAD-->" in html and "<!--PWA-REG-->" in html
html = html.replace("<!--PWA-HEAD-->", head).replace("<!--PWA-REG-->", reg)
open(p, "w", encoding="utf-8").write(html)
files = ["./"]
for root, _, fs in os.walk("dist-web"):
    for f in fs:
        if f in ("sw.js", "_headers"): continue
        files.append("./" + os.path.relpath(os.path.join(root, f), "dist-web").replace(os.sep, "/"))
sw = open("dist-web/sw.js", encoding="utf-8").read().replace("__VERSION__", ver).replace("__FILES__", json.dumps(sorted(files)))
open("dist-web/sw.js", "w", encoding="utf-8").write(sw)
print("OK dist-web", ver, len(files), "files")
