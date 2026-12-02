import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile


ROOT = Path(__file__).resolve().parents[1]
DEMO = ROOT / "examples" / "field-report.pptx"
SCRIPTS = ROOT / "skills" / "slide-handoff-check" / "scripts"
sys.path.insert(0, str(SCRIPTS))
import slide_handoff as handoff


class SlideHandoffTests(unittest.TestCase):
    def test_actual_deck_native_inventory(self):
        editable, picture, hidden = handoff.inspect(DEMO)
        self.assertEqual(editable["objects"]["editable_text_shapes"], 2)
        self.assertEqual(editable["objects"]["tables"], 1)
        self.assertEqual(editable["editable_content_objects"], 3)
        self.assertTrue(editable["speaker_notes"])
        self.assertTrue(picture["picture_only"])
        self.assertEqual(picture["objects"]["pictures"], 1)
        self.assertEqual(picture["editable_content_objects"], 0)
        self.assertFalse(picture["speaker_notes"])
        self.assertTrue(hidden["hidden"])

    def test_checks_exit_with_exact_slide_numbers_and_keep_bytes(self):
        original = DEMO.read_bytes()
        result = self.run_cli(DEMO, "--require-editable", "--require-notes", "--no-hidden", "--min-slides", "4")
        self.assertEqual(result.returncode, 1, result.stderr)
        report = json.loads(result.stdout)
        self.assertEqual([(entry["slide"], entry["check"]) for entry in report["findings"]], [
            (2, "missing-editable-content"), (2, "missing-speaker-notes"), (3, "hidden-slide"), (None, "too-few-slides"),
        ])
        self.assertEqual(DEMO.read_bytes(), original)
        self.assertEqual(self.run_cli(DEMO).returncode, 0)

    def test_follows_presentation_order_and_rejects_missing_slide(self):
        namespace = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
        with tempfile.TemporaryDirectory() as folder, ZipFile(DEMO) as source:
            root = ET.fromstring(source.read("ppt/presentation.xml"))
            order = root.find(namespace + "sldIdLst")
            order[:] = list(reversed(order))
            reordered = Path(folder) / "reordered.pptx"
            broken = Path(folder) / "missing.pptx"
            with ZipFile(reordered, "w") as dest, ZipFile(broken, "w") as incomplete:
                for part in source.namelist():
                    data = ET.tostring(root) if part == "ppt/presentation.xml" else source.read(part)
                    dest.writestr(part, data)
                    if part != "ppt/slides/slide2.xml":
                        incomplete.writestr(part, data)
            self.assertTrue(handoff.inspect(reordered)[0]["hidden"])
            result = self.run_cli(broken)
            self.assertEqual(result.returncode, 2)
            self.assertIn("ppt/slides/slide2.xml", result.stderr)

    def test_has_picture_even_when_an_unused_placeholder_remains(self):
        namespace = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
        part = "ppt/slides/slide2.xml"
        with tempfile.TemporaryDirectory() as folder, ZipFile(DEMO) as source:
            root = ET.fromstring(source.read(part))
            tree = root.find(f"{namespace}cSld/{namespace}spTree")
            shape = ET.SubElement(tree, namespace + "sp")
            props = ET.SubElement(shape, namespace + "nvSpPr")
            nv_props = ET.SubElement(props, namespace + "nvPr")
            ET.SubElement(nv_props, namespace + "ph", {"type": "title"})
            modified = Path(folder) / "blank-title.pptx"
            with ZipFile(modified, "w") as dest:
                for filename in source.namelist():
                    dest.writestr(filename, ET.tostring(root) if filename == part else source.read(filename))
            slide = handoff.inspect(modified)[1]
            self.assertTrue(slide["picture_only"])
            self.assertEqual(slide["objects"]["empty_placeholders"], 1)

    def run_cli(self, path, *flags):
        return subprocess.run([sys.executable, str(SCRIPTS / "slide_handoff.py"), str(path), "--format", "json", *flags],
                              capture_output=True, text=True, encoding="utf-8")


if __name__ == "__main__":
    unittest.main()
