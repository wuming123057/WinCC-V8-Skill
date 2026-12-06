# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Offline tests for the index parser; no PDF is opened."""

import importlib.util
import sys
import unittest
from pathlib import Path

sys.dont_write_bytecode = True
SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "build_api_index.py"
SPEC = importlib.util.spec_from_file_location("build_api_index", SCRIPT)
assert SPEC is not None and SPEC.loader is not None
builder = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(builder)


def parse(*rows):
    return builder.parse_entries([(3310, level, text) for level, text in rows])


class FragmentTests(unittest.TestCase):
    def test_same_baseline_fragments_rejoin_wrapped_words(self):
        fragments = [(56.7, 622.7, "abor\n"), (76.8, 622.7, "t,\xa01359\n"), (56.7, 610.7, "1360, 1361\n")]
        self.assertEqual(
            builder.fragments_to_lines(fragments),
            [(56.7, "abort,\xa01359"), (56.7, "1360, 1361")],
        )

    def test_header_and_footer_are_dropped(self):
        fragments = [(56.7, 682.8, "索引"), (56.7, 600.0, "Tag, 5"), (56.7, 33.4, " 3309")]
        self.assertEqual(builder.fragments_to_lines(fragments), [(56.7, "Tag, 5")])

    def test_levels_follow_page_parity_and_column(self):
        self.assertEqual(builder.line_level(56.7, 3309), 0)
        self.assertEqual(builder.line_level(70.9, 3309), 1)
        self.assertEqual(builder.line_level(318.9, 3309), 0)
        self.assertEqual(builder.line_level(333.1, 3309), 1)
        self.assertEqual(builder.line_level(42.5, 3310), 0)
        self.assertEqual(builder.line_level(318.9, 3310), 1)
        with self.assertRaises(ValueError):
            builder.line_level(531.8, 3309)


class EntryTests(unittest.TestCase):
    def test_entry_with_multiple_pages_and_numeric_continuation(self):
        entries = parse((0, "abort, 1359, 1360,"), (0, "1361, 1362"), (0, "abs, 1359"))
        self.assertEqual(entries[0], {"term": "abort", "context": "", "pages": [1359, 1360, 1361, 1362]})
        self.assertEqual(entries[1]["term"], "abs")

    def test_children_inherit_parent_context_across_columns(self):
        entries = parse((0, "Save, 80"), (1, "Module, 62"), (0, "Save As..."), (1, "Applying, 1093"), (2, "Deep, 7"))
        contexts = {e["term"]: e["context"] for e in entries}
        self.assertEqual(contexts["Module"], "Save")
        self.assertEqual(contexts["Applying"], "Save As...")
        self.assertEqual(contexts["Deep"], "Save As... > Applying")
        self.assertNotIn("Save As...", contexts)

    def test_orphan_child_at_column_start_has_no_invented_parent(self):
        entries = parse((1, "Orphan, 9"))
        self.assertEqual(entries, [{"term": "Orphan", "context": "", "pages": [9]}])

    def test_letter_headings_reset_context_and_are_not_entries(self):
        entries = parse((0, "Save, 80"), (0, "S"), (1, "Child, 1"))
        self.assertEqual([e["term"] for e in entries], ["Save", "Child"])
        self.assertEqual(entries[1]["context"], "")

    def test_name_keeps_internal_commas_and_nbsp(self):
        entries = parse((0, 'Dialog "Info",\xa077, 79'), (0, "Action configuring,   2167"))
        self.assertEqual(entries[0]["term"], 'Dialog "Info"')
        self.assertEqual(entries[0]["pages"], [77, 79])
        self.assertEqual(entries[1]["pages"], [2167])


class PageTests(unittest.TestCase):
    def test_collapse_pages(self):
        self.assertEqual(builder.collapse_pages([5, 3, 4, 4, 9, 11, 12]), "3-5,9,11-12")

    def test_area_boundaries(self):
        self.assertEqual(builder.area_of(2278), "vba-reference")
        self.assertEqual(builder.area_of(1880), "c-internal-functions")
        self.assertEqual(builder.area_of(1010), "vbs-reference")
        self.assertEqual(builder.area_of(165), "vbs-reference")
        self.assertEqual(builder.area_of(3215), "vba-other-editors")
        self.assertEqual(builder.area_of(2), "front-matter")


if __name__ == "__main__":
    unittest.main()
