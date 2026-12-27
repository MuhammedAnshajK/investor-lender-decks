"""README images: a 2x2 contact sheet of four key slides per deck (needs pdftoppm, pdftotext)."""
import glob, json, os, subprocess, tempfile
from PIL import Image

KEYS = {"investor": ["Revenue up", "Three cases", "Base case returns"],
        "lender": ["indicative terms", "Cash flow covers", "What the downside assumes"]}

for f in sorted(glob.glob("decks/*.pdf")):
    slug = os.path.basename(f)[:-4]
    kind = json.load(open(f"data/{slug}.json"))["kind"]
    tmp = tempfile.mkdtemp()
    subprocess.run(["pdftoppm", "-png", "-r", "110", f, f"{tmp}/p"], check=True)
    files = sorted(glob.glob(f"{tmp}/p-*.png"))
    pages = [1]
    for k in KEYS[kind]:
        for p in range(1, len(files) + 1):
            t = subprocess.run(["pdftotext", "-f", str(p), "-l", str(p), f, "-"], capture_output=True, text=True).stdout
            if k in t:
                pages.append(p)
                break
    ims = [Image.open(files[p - 1]).convert("RGB") for p in pages]
    w, h = ims[0].size
    g = 16
    sheet = Image.new("RGB", (w * 2 + g * 3, h * 2 + g * 3), (225, 228, 232))
    for i, im in enumerate(ims):
        sheet.paste(im, (g + (i % 2) * (w + g), g + (i // 2) * (h + g)))
    os.makedirs("images", exist_ok=True)
    sheet.save(f"images/{slug}.png")
    print(slug, pages)
