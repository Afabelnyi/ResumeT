import base64, pathlib, sys

base = pathlib.Path(__file__).parent
template = (base / "template.html").read_text(encoding="utf-8")


def b64(name: str) -> str:
    return base64.b64encode((base / "assets" / name).read_bytes()).decode("ascii")


html = template.replace("__PHOTO_B64__", b64("photo.jpg"))
html = html.replace("__COVER_B64__", b64("game-cover.jpg"))

out = base / "index.html"
out.write_text(html, encoding="utf-8")
print(f"wrote {out} ({out.stat().st_size/1024:.0f} KB)")

pt = (base / "print-template.html").read_text(encoding="utf-8")
pthtml = pt.replace("__PHOTO_B64__", b64("photo.jpg"))
pout = base / "print.html"
pout.write_text(pthtml, encoding="utf-8")
print(f"wrote {pout} ({pout.stat().st_size/1024:.0f} KB)")
