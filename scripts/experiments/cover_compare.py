import sys
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from subprocess import check_output
from zipfile import ZipFile

from docx import Document
from PIL import Image, ImageChops

root = Path(sys.argv[1])


def page(name, i):
    return Image.open(
        BytesIO(
            check_output(
                ["pdftoppm", "-q", "-singlefile", "-f", str(i), "-r", "96", "-png", str(root / (name + ".pdf"))]
            )
        )
    ).convert("RGB")


def delta(a, b):
    assert a.size == b.size
    return sum(
        1
        for r, g, b in zip(*(band.tobytes() for band in ImageChops.difference(a, b).split()), strict=True)
        if r or g or b
    )


def images(name):
    with ZipFile(root / (name + ".docx")) as z:
        return {sha256(z.read(x)).hexdigest() for x in z.namelist() if x.startswith("word/media/")}


base = [page("base", i) for i in range(1, 7)]
for name in ("full", "drift", "table", "image", "tight", "overflow"):
    d = Document(root / (name + "-final.docx"))
    src = page(("full" if name == "drift" else name) + "-source", 1)
    actual = page(name, 1)
    diff = delta(src, actual)
    print(
        name,
        diff,
        [delta(b, page(name, i + (3 if name == "overflow" else 2))) for i, b in enumerate(base)],
        images(name + "-source") <= images(name + "-final"),
        len(d.sections),
    )
    assert (diff > 0) == (name == "drift") and images(name + "-source") <= images(name + "-final"), name
    if name == "full":
        print(d.tables[0].cell(1, 1).text)
        grid = Image.new("RGB", (1325, 360), "#cccccc")
        for i, p in enumerate((src, actual, page("drift", 1), page("full", 2), page("full", 4))):
            p.thumbnail((264, 360))
            grid.paste(p, (i * 265, 0))
        grid.save(root / "comparison.png")
