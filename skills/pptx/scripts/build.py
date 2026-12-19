"""Build an editable PowerPoint presentation from a JSON file."""

import argparse
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile

try:
    from PIL import Image
    from pptx import Presentation
    from pptx.util import Pt
except ImportError as exc:
    raise SystemExit(f"{exc}. Run: python -m pip install -r \"{Path(__file__).parents[1] / 'requirements.txt'}\"")

from drawing import Page, STYLES, fields, require, string
from layouts import render


def compose(doc, folder):
    fields(doc, "title style slides", "palette author")
    style = string(doc["style"], "style")
    if style == "esai":  # Keep decks saved with the original style ID readable.
        style = "essay"
    require(style in STYLES, "Choose a style: " + ", ".join(STYLES))
    palette = doc.get("palette", {})
    fields(palette, "", "ink paper accent")
    slides = doc["slides"]
    require(isinstance(slides, list) and slides, "slides must be a nonempty list.")
    deck = Presentation()
    deck.slide_width, deck.slide_height = Pt(960), Pt(540)
    properties = deck.core_properties
    properties.title = string(doc["title"], "title")
    properties.author = string(doc["author"], "author") if "author" in doc else ""
    properties.comments = ""
    # The default template names a python-pptx contributor and dates the deck 2013.
    properties.last_modified_by = properties.author
    properties.revision = 1
    now = datetime.now(timezone.utc).replace(microsecond=0, tzinfo=None)
    properties.created = properties.modified = now
    recent = []
    for i, spec in enumerate(slides, 1):
        try:
            require(isinstance(spec, dict), "Each slide must be a JSON object.")
            layout = string(spec.get("layout"), "layout")
            slide = deck.slides.add_slide(deck.slide_layouts[6])
            page = Page(slide, style, palette, spec.get("bg", "paper"), folder)
            render(page, spec)
            recent.append(layout)
            if layout != "canvas" and recent[-3:] == [layout] * 3:
                print(f"Check the pacing: slides {i-2} to {i} all use {layout}.", file=sys.stderr)
            if spec.get("title", "").lower().strip("!. ") in ("thanks", "thank you", "conclusion", "agenda"):
                print(f"Slide {i}: consider a title that names the point or action.", file=sys.stderr)
        except (ValueError, OSError, TypeError, OverflowError) as exc:
            raise ValueError(f"Slide {i}: {exc}") from exc
    return deck


def preview(pptx, dest, count):
    require(sys.platform == "win32", "--preview requires desktop PowerPoint on Windows. Run without --preview.")
    script = Path(__file__).with_name("preview.ps1")
    subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-File", str(script), str(pptx)],
                   check=True, timeout=120)
    cols = min(2, count)
    rows = (count + cols - 1) // cols
    w, h, gap = 640, 360, 16
    sheet = Image.new("RGB", (cols * (w + gap) + gap, rows * (h + gap) + gap), "#DDDAD4")
    for index in range(count):
        with Image.open(pptx.parent / f"{index + 1}.png") as image:
            thumb = image.resize((w, h), Image.Resampling.LANCZOS)
            sheet.paste(thumb, (gap + (index % cols) * (w + gap), gap + (index // cols) * (h + gap)))
    sheet.save(dest, "JPEG", quality=94, subsampling=0)


def build(args):
    source = args.input.resolve()
    require(source.suffix.lower() == ".json", "The input filename must end in .json.")
    doc = json.loads(source.read_text(encoding="utf-8-sig"))
    deck = compose(doc, source.parent)
    count = len(deck.slides)
    if args.check:
        print(f"Validation passed. Slides: {count}. Style: {doc['style']}.")
        return
    dest = (args.output or source.with_suffix(".pptx")).absolute()
    require(dest.suffix.lower() == ".pptx", "The output filename must end in .pptx.")
    paths = [dest]
    if args.preview:
        paths.append(dest.with_suffix(".preview.jpg"))
    for path in paths:
        require(not path.is_symlink(), f"Output path is a symbolic link: {path}")
        require(args.force or not path.exists(), f"File already exists: {path}. Choose another name or use --force.")
    dest.parent.mkdir(parents=True, exist_ok=True)
    # Keep previous output intact if the PowerPoint export or round-trip fails.
    with tempfile.TemporaryDirectory(dir=dest.parent) as work:
        temp = Path(work) / "slides.pptx"
        deck.save(temp)
        require(len(Presentation(temp).slides) == count, "Slide count changed after saving.")
        if args.preview:
            preview(temp, temp.with_suffix(".jpg"), count)
        for ready, target in zip((temp, temp.with_suffix(".jpg")), paths):
            if args.force:
                os.replace(ready, target)
            else:
                os.link(ready, target)
    print(f"Saved {dest} (slides: {count}, style: {doc['style']}).")
    if args.preview:
        print(f"PowerPoint preview: {paths[1]}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="UTF-8 JSON file")
    parser.add_argument("-o", "--output", type=Path, help="Output .pptx path (defaults to the input folder)")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--check", action="store_true", help="Validate the deck without writing output")
    mode.add_argument("--preview", action="store_true", help="Also export a .preview.jpg using PowerPoint for Windows")
    parser.add_argument("--force", action="store_true", help="Replace existing output files")
    try:
        build(parser.parse_args())
    except (ValueError, OSError, subprocess.SubprocessError) as exc:
        parser.exit(1, f"Error: {exc}\n")
