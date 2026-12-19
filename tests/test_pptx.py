import io
import json
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

SKILL = Path(__file__).resolve().parents[1] / "skills" / "pptx"
INSTALLER = SKILL.parents[1] / "install.py"
SCRIPTS = SKILL / "scripts"
sys.path.insert(0, str(SCRIPTS))
from build import compose


def example(name):
    return json.loads((SKILL / "examples" / f"{name}.json").read_text(encoding="utf-8"))


def reference_examples():
    doc = (SKILL / "references" / "format.md").read_text(encoding="utf-8")
    return [json.loads(code) for code in re.findall(r"```json\n(.*?)```", doc, re.S)]


def document(slide):
    return {"title": "Test", "style": "studio", "slides": [slide]}


class TestPptx(unittest.TestCase):
    def test_local_install(self):
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            command = [sys.executable, INSTALLER]
            for _ in range(2):
                subprocess.run(command, cwd=root, check=True, capture_output=True)
            skill = root / ".agents/skills/pptx/SKILL.md"
            self.assertEqual(skill.read_bytes(), (SKILL / "SKILL.md").read_bytes())
            self.assertEqual((root / ".opencode/commands/pptx.md").read_bytes(),
                             (INSTALLER.parent / "commands/pptx.md").read_bytes())
            skill.write_text("Local edits", encoding="utf-8")
            conflict = subprocess.run(command, cwd=root, capture_output=True, text=True)
            self.assertNotEqual(conflict.returncode, 0)
            self.assertIn("Local file differs", conflict.stderr)
            self.assertEqual(skill.read_text(encoding="utf-8"), "Local edits")
            subprocess.run([*command, "--force"], cwd=root, check=True, capture_output=True)
            self.assertEqual(skill.read_bytes(), (SKILL / "SKILL.md").read_bytes())

    def test_install_into_another_project(self):
        with tempfile.TemporaryDirectory() as folder:
            parent = Path(folder)
            project = parent / "Workshop slides"
            command = [sys.executable, INSTALLER, "--target", project.name]
            missing = subprocess.run(command, cwd=parent, capture_output=True, text=True)
            self.assertNotEqual(missing.returncode, 0)
            self.assertIn("existing project directory", missing.stderr)
            project.mkdir()
            subprocess.run(command, cwd=parent, check=True, capture_output=True)
            self.assertFalse((parent / ".agents").exists())
            self.assertFalse((parent / ".opencode").exists())
            self.assertFalse((project / ".agents/venvs").exists())
            self.assertTrue((project / ".opencode/commands/pptx.md").is_file())
            skill = project / ".agents/skills/pptx"
            for path in ("SKILL.md", "references/format.md", "references/design.md", "requirements.txt"):
                self.assertEqual((skill / path).read_bytes(), (SKILL / path).read_bytes())
            subprocess.run([sys.executable, "-B", skill / "scripts/build.py", skill / "examples/waterline.json",
                            "-o", "output/test.pptx"], cwd=project, check=True, capture_output=True)
            self.assertEqual(len(Presentation(project / "output/test.pptx").slides), 4)

    def test_setup_preserves_unrelated_directory(self):
        with tempfile.TemporaryDirectory() as folder:
            env = Path(folder) / ".agents/venvs/pptx"
            env.mkdir(parents=True)
            marker = env / "keep.txt"
            marker.write_bytes(b"Existing project files")
            result = subprocess.run([sys.executable, INSTALLER, "--setup", "--force"], cwd=folder,
                                    capture_output=True, text=True)
            self.assertNotEqual(result.returncode, 0)
            self.assertIn("Cannot use this path", result.stderr)
            self.assertEqual(list(env.iterdir()), [marker])
            self.assertEqual(marker.read_bytes(), b"Existing project files")

    def test_examples_round_trip(self):
        for name, count in [("waterline", 4), ("foldout-menu", 4)]:
            with self.subTest(example=name):
                doc = example(name)
                buffer = io.BytesIO()
                compose(doc, SKILL / "examples").save(buffer)
                with ZipFile(buffer) as archive:
                    self.assertIsNone(archive.testzip())
                deck = Presentation(buffer)
                self.assertEqual(len(deck.slides), count)
                self.assertEqual(deck.slide_width * 9, deck.slide_height * 16)
                for spec, slide in zip(doc["slides"], deck.slides):
                    self.assertIn(spec["notes"], slide.notes_slide.notes_text_frame.text)
                    self.assertTrue(any(sh.has_text_frame and sh.text for sh in slide.shapes))
                    if "visual" in spec:
                        self.assertTrue(any(sh.shape_type == MSO_SHAPE_TYPE.GROUP for sh in slide.shapes))
                    for sh in slide.shapes:
                        self.assertGreaterEqual(min(sh.left, sh.top), 0)
                        self.assertLessEqual(sh.left + sh.width, deck.slide_width + 1)
                        self.assertLessEqual(sh.top + sh.height, deck.slide_height + 1)

    def test_invalid_slides_identify_the_problem(self):
        chart = reference_examples()[1]
        text = {"type": "text", "text": "Hello", "box": [30, 30, 100, 80], "size": 20}
        cases = [
            ({"layout": "fake"}, "Unknown layout"),
            ({"layout": "statement", "title": "X", "typo": False}, "Unknown fields"),
            ({"layout": "statement", "title": "A" * 1000}, "does not fit"),
            ({k: v for k, v in chart.items() if k != "source"}, "source"),
            (dict(chart, data=[["a", True], ["b", 1]]), "number"),
            (dict(chart, data=[["a", 1], ["b", float("nan")]]), "number"),
            (dict(chart, data=[["=1+2", 1], ["b", 2]]), "Label"),
            (dict(chart, focus="Other"), "focus"),
            ({"layout": "canvas", "items": [text, text]}, "overlap"),
            ({"layout": "canvas", "items": [dict(text, color="paper")]}, "Contrast"),
            ({"layout": "canvas", "items": [dict(text, box=[901, 9, 100, 80])]}, "outside the slide"),
            ({"layout": "poster", "title": "X", "body": "Y",
              "visual": {"file": "../file.png", "alt": "Test"}}, "relative"),
        ]
        for slide, error in cases:
            with self.subTest(error=error):
                with self.assertRaisesRegex(ValueError, f"Slide 1: .*{error}"):
                    compose(document(slide), SKILL)

    def test_workshop_chart_round_trip(self):
        chart = reference_examples()[1]
        buffer = io.BytesIO()
        compose(document(chart), SKILL).save(buffer)
        with ZipFile(buffer) as archive:
            self.assertTrue(any(p.endswith(".xlsx") for p in archive.namelist()))
        slide = Presentation(buffer).slides[0]
        saved = next(sh.chart for sh in slide.shapes if sh.has_chart)
        self.assertEqual(saved.series[0].values, (3, 18, 7, 2))
        self.assertIn(chart["source"], slide.notes_slide.notes_text_frame.text)

    def test_metadata_has_no_template_identity(self):
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "deck.json"
            source.write_text(json.dumps(document({"layout": "statement", "title": "Title"})), encoding="utf-8")
            subprocess.run([sys.executable, SCRIPTS / "build.py", source], check=True, capture_output=True)
            with ZipFile(source.with_suffix(".pptx")) as archive:
                core = archive.read("docProps/core.xml")
            self.assertNotIn(b"Steve Canny", core)
            self.assertNotIn(b"2013-01-27", core)
            properties = Presentation(source.with_suffix(".pptx")).core_properties
            self.assertEqual(properties.author, "")
            self.assertEqual(properties.last_modified_by, "")
            self.assertGreaterEqual(properties.created.year, 2025)

    def test_reference_json_and_local_images(self):
        deck, chart, image, canvas = reference_examples()
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder).resolve()
            (root / "assets").mkdir()
            Image.new("RGB", (200, 100), "white").save(root / image["file"])
            deck["slides"].extend([chart, canvas])
            for mode in ["contain", "cover"]:
                deck["slides"].append({"layout": "feature", "visual": dict(image, fit=mode),
                                        "title": "Sign", "body": "Look to the left."})
            slides = compose(deck, root).slides
            self.assertEqual(slides[-2].shapes[0].width, slides[-2].shapes[0].height * 2)
            self.assertGreater(slides[-1].shapes[0].crop_left, 0)
            self.assertIn(image["alt"], slides[-1].shapes[0]._element.xml)

    def test_cli_check_and_overwrite(self):
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "sample deck.json"
            target = source.with_suffix(".pptx")
            source.write_text(json.dumps(document({"layout": "statement", "title": "Title"})), encoding="utf-8")

            def run(*args):
                return subprocess.run([sys.executable, SCRIPTS / "build.py", source, *args], capture_output=True)

            self.assertEqual(run("--check").returncode, 0)
            self.assertFalse(target.exists())
            self.assertEqual(run().returncode, 0)
            self.assertEqual(Presentation(target).slides[0].shapes[0].text, "Title")
            target.write_bytes(b"old")
            self.assertNotEqual(run().returncode, 0)
            self.assertEqual(target.read_bytes(), b"old")
            self.assertEqual(run("--force").returncode, 0)
            valid = target.read_bytes()
            source.write_text("{}", encoding="utf-8")
            self.assertNotEqual(run("--force").returncode, 0)
            self.assertEqual(target.read_bytes(), valid)


if __name__ == "__main__":
    unittest.main()
