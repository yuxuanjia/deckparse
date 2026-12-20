import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from deckparse import parse, markdown


class DeckTests(unittest.TestCase):
    ppt = "examples/garden.pptx"

    def test_visibility_and_notes(self):
        pages = parse(self.ppt)["pages"]
        self.assertEqual([p["page"] for p in pages], [1, 3, 4])
        self.assertNotIn("notes", pages[0])
        all_pages = parse(self.ppt, True, True)["pages"]
        self.assertTrue(all_pages[1]["hidden"])
        self.assertIn("opening cue", all_pages[0]["notes"])

    def test_structure(self):
        last = parse(self.ppt)["pages"][-1]
        self.assertEqual(last["section"], "Movement")
        self.assertEqual(last["tables"][0][0], ["Gate", "4"])
        self.assertEqual(last["charts"][0]["series"][0]["values"], [4, 9])

    def test_assets(self):
        with TemporaryDirectory() as tmp:
            item = parse(self.ppt, assets=Path(tmp))
            self.assertTrue((Path(tmp)/item["pages"][0]["images"][0]).is_file())
            with self.assertRaises(FileExistsError):
                parse(self.ppt, assets=Path(tmp))

    def test_pdf(self):
        doc = parse("examples/parallel.pdf")
        self.assertEqual(doc["count"], 3)
        self.assertIn("Crossings", markdown(doc))
