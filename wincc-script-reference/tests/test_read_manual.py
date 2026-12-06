# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Offline regression tests; no WinCC or source-manual mutation."""

import contextlib
import importlib.util
import io
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

sys.dont_write_bytecode = True
SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "read_manual.py"
SPEC = importlib.util.spec_from_file_location("read_manual", SCRIPT)
assert SPEC is not None and SPEC.loader is not None
manual = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(manual)


class ManualLookupTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        self.pdf = Path(self.directory.name) / "source.pdf"
        self.pdf.touch()
        self.reader = Mock()
        self.reader.pages = [
            Mock(extract_text=Mock(return_value="Page one: AddAction")),
            Mock(extract_text=Mock(return_value="Page two: SourceCode")),
            Mock(extract_text=Mock(return_value="Page three: AddAction")),
            Mock(extract_text=Mock(return_value="Page four")),
        ]
        self.reader_patch = patch.object(manual, "PdfReader", return_value=self.reader)
        self.reader_patch.start()
        self.addCleanup(self.reader_patch.stop)

    def args(self, *arguments):
        return manual.build_parser().parse_args(["--pdf", str(self.pdf), *arguments])

    def test_info(self):
        result = manual.query(self.args("--info"))
        self.assertEqual(result["page_count"], 4)
        self.assertEqual(result["source"], str(self.pdf.resolve()))
        self.assertEqual(result["status"], "Info")
        for page in self.reader.pages:
            page.extract_text.assert_not_called()

    def test_one_based_page(self):
        result = manual.query(self.args("--page", "2"))
        self.assertEqual(result["pages"], [{"pdf_page": 2, "text": "Page two: SourceCode"}])
        self.reader.pages[0].extract_text.assert_not_called()

    def test_three_page_boundary(self):
        result = manual.query(self.args("--page", "1", "--through", "3"))
        self.assertEqual(len(result["pages"]), 3)
        self.reader.pages[3].extract_text.assert_not_called()

    def test_invalid_read_ranges(self):
        for start, end in (("1", "4"), ("3", "2"), ("4", "5"), ("5", "5")):
            with self.subTest(start=start, end=end), self.assertRaises(ValueError):
                manual.query(self.args("--page", start, "--through", end))

    def test_literal_case_insensitive_search(self):
        result = manual.query(self.args("--find", "addaction", "--start", "1", "--end", "4"))
        self.assertEqual([hit["pdf_page"] for hit in result["hits"]], [1, 3])
        self.assertTrue(result["complete_range_scanned"])
        literal = manual.query(self.args("--find", "Add.*", "--start", "1", "--end", "4"))
        self.assertEqual(literal["status"], "NotFound")

    def test_hit_limit_marks_incomplete_search(self):
        result = manual.query(self.args("--find", "AddAction", "--start", "1", "--end", "4", "--limit", "1"))
        self.assertFalse(result["complete_range_scanned"])
        self.assertEqual(result["scanned_through"], 1)
        self.reader.pages[1].extract_text.assert_not_called()

    def test_hit_limit_on_final_page_is_complete(self):
        result = manual.query(self.args("--find", "SourceCode", "--start", "1", "--end", "2", "--limit", "1"))
        self.assertTrue(result["complete_range_scanned"])

    def test_search_requires_both_bounds(self):
        for bounds in ((), ("--start", "1"), ("--end", "3")):
            with self.subTest(bounds=bounds), self.assertRaises(ValueError):
                manual.query(self.args("--find", "AddAction", *bounds))

    def test_invalid_search_ranges(self):
        for start, end in (("3", "2"), ("1", "5")):
            with self.subTest(start=start, end=end), self.assertRaises(ValueError):
                manual.query(self.args("--find", "AddAction", "--start", start, "--end", end))

    def test_search_page_limit(self):
        self.reader.pages = [Mock()] * 301
        with self.assertRaises(ValueError):
            manual.query(self.args("--find", "AddAction", "--start", "1", "--end", "301"))

    def test_invalid_search_term(self):
        with self.assertRaises(ValueError):
            manual.query(self.args("--find", " ", "--start", "1", "--end", "4"))

    def test_option_dependencies_and_hit_cap(self):
        for options in (
            ("--info", "--through", "2"),
            ("--page", "1", "--start", "1"),
            ("--info", "--end", "1"),
            ("--find", "x", "--start", "1", "--end", "4", "--limit", "21"),
        ):
            with self.subTest(options=options), self.assertRaises(ValueError):
                manual.query(self.args(*options))

    def test_textless_page_is_explicit_failure(self):
        for text in (None, "", " \n"):
            self.reader.pages[1].extract_text.return_value = text
            with self.subTest(text=text), self.assertRaisesRegex(ValueError, "page 2"):
                manual.query(self.args("--page", "2"))
            with self.subTest(search=text), self.assertRaisesRegex(ValueError, "page 2"):
                manual.query(self.args("--find", "absent", "--start", "1", "--end", "3"))

    def test_missing_source(self):
        self.pdf.unlink()
        with self.assertRaises(FileNotFoundError):
            manual.query(self.args("--info"))

    def test_missing_source_names_default_location_and_override(self):
        self.pdf.unlink()
        with self.assertRaises(FileNotFoundError) as caught:
            manual.query(self.args("--info"))
        message = str(caught.exception)
        self.assertIn(str(self.pdf), message)
        self.assertIn(str(manual.MANUALS_DIR / manual.MANUAL_NAME), message)
        self.assertIn("--pdf", message)

    def test_default_manual_is_inside_the_skill_folder(self):
        skill = SCRIPT.parents[1]
        self.assertEqual(manual.MANUALS_DIR, skill / "manuals")
        default = manual.build_parser().parse_args(["--info"]).pdf
        self.assertEqual(default, skill / "manuals" / manual.MANUAL_NAME)
        self.assertEqual(default.parent.parent, skill)

    def test_non_pdf_source(self):
        source = Path(self.directory.name) / "source.txt"
        source.touch()
        args = manual.build_parser().parse_args(["--pdf", str(source), "--info"])
        with self.assertRaisesRegex(ValueError, "local PDF"):
            manual.query(args)

    def test_main_outputs_json_and_exit_codes(self):
        for options, expected in ((("--page", "1"), 0), (("--find", "absent", "--start", "1", "--end", "4"), 1)):
            with self.subTest(options=options), contextlib.redirect_stdout(io.StringIO()) as output:
                code = manual.main(["--pdf", str(self.pdf), *options])
            self.assertEqual(code, expected)
            self.assertIn("status", json.loads(output.getvalue()))

    def test_main_reports_error_without_success_output(self):
        with contextlib.redirect_stdout(io.StringIO()) as output, contextlib.redirect_stderr(io.StringIO()) as errors:
            code = manual.main(["--pdf", str(self.pdf), "--page", "5"])
        self.assertEqual(code, 2)
        self.assertEqual(output.getvalue(), "")
        self.assertIn("Manual lookup failed", errors.getvalue())

    def test_positive_integer_validation(self):
        for value in ("0", "-1", "bad"):
            with self.subTest(value=value), contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit):
                self.args("--page", value)


class IndexLookupTests(unittest.TestCase):
    def setUp(self):
        self.directory = tempfile.TemporaryDirectory()
        self.addCleanup(self.directory.cleanup)
        folder = Path(self.directory.name)
        (folder / "api-index.tsv").write_text(
            "term\tcontext\tarea\tpages\n"
            "AddAction\tMethods\tvba-reference\t2278\n"
            "Methods:Write\t\tvbs-reference\t1010\n"
            "Tag\tProperties\tvba-reference\t3054\n"
            "Tag Object\t\tvbs-reference\t165\n"
            "Properties in VBS:Tag\t\tvbs-reference\t700\n"
            "SourceCode\tProperties\tvba-reference\t3043\n",
            encoding="utf-8",
        )
        (folder / "manual-toc.tsv").write_text(
            "level\tstart\tend\ttitle\n"
            "1\t13\t127\t1.1 VBS\n"
            "1\t2065\t2216\t3.1 Triggers in VBA\n"
            "2\t82\t93\t1.10.7 Triggers\n",
            encoding="utf-8",
        )
        self.folder = folder

    def args(self, *arguments):
        return manual.build_parser().parse_args(["--index-dir", str(self.folder), *arguments])

    def test_api_ranks_exact_then_prefix_then_substring(self):
        result = manual.query(self.args("--api", "tag"))
        self.assertEqual(result["status"], "Found")
        self.assertEqual(
            [entry["term"] for entry in result["entries"]],
            ["Tag", "Properties in VBS:Tag", "Tag Object"],
        )
        self.assertFalse(result["truncated"])

    def test_api_matches_last_segment_of_qualified_name(self):
        result = manual.query(self.args("--api", "write"))
        self.assertEqual(result["entries"][0]["term"], "Methods:Write")
        self.assertEqual(result["entries"][0]["pages"], "1010")

    def test_api_area_filter_and_context_match(self):
        result = manual.query(self.args("--api", "tag", "--area", "vbs-reference"))
        self.assertEqual([e["term"] for e in result["entries"]], ["Properties in VBS:Tag", "Tag Object"])
        by_context = manual.query(self.args("--api", "methods"))
        self.assertEqual(by_context["entries"][0]["term"], "Methods:Write")
        self.assertIn("AddAction", [e["term"] for e in by_context["entries"]])

    def test_api_limit_marks_truncation(self):
        result = manual.query(self.args("--api", "tag", "--limit", "1"))
        self.assertEqual(len(result["entries"]), 1)
        self.assertEqual(result["total_matches"], 3)
        self.assertTrue(result["truncated"])

    def test_toc_lookup_uses_start_page_order(self):
        result = manual.query(self.args("--toc", "trigger"))
        self.assertEqual([row["start"] for row in result["sections"]], ["82", "2065"])

    def test_not_found_exit_code_and_no_pdf_needed(self):
        with contextlib.redirect_stdout(io.StringIO()) as output:
            code = manual.main(["--index-dir", str(self.folder), "--api", "absent"])
        self.assertEqual(code, 1)
        self.assertEqual(json.loads(output.getvalue())["status"], "NotFound")

    def test_invalid_index_options(self):
        for options in (
            ("--api", " "),
            ("--api", "tag", "--through", "2"),
            ("--api", "tag", "--limit", "101"),
            ("--toc", "trigger", "--area", "vbs-guide"),
            ("--example", "tag", "--area", "vbs-guide"),
            ("--find", "x", "--start", "1", "--end", "2", "--area", "vbs-guide"),
        ):
            with self.subTest(options=options), self.assertRaises(ValueError):
                manual.query(self.args(*options))

    def test_missing_index_file_is_an_error(self):
        (self.folder / "api-index.tsv").unlink()
        with self.assertRaises(FileNotFoundError):
            manual.query(self.args("--api", "tag"))

    def write_catalog(self):
        (self.folder / "examples-catalog.tsv").write_text(
            "page\tlanguage\tsection\ttitles\tapis\tids\tcode_lines\n"
            "1012\tvbs\t1.15.5.7 Methods U to Z\t\tTags,Value,Write\tVBS104\t5\n"
            "1027\tvbs\t1.16.2.9 Example: Writing tag values\t\tTags,Write,Read,Value\tVBS128,VBS129\t8\n"
            "1978\tc\t2.15.4.3 Examples\tGetTagBit example\tGetTagBit\t\t9\n"
            "2278\tvba\t3.6.1.6 Methods\tAddAction Method\tAddHMIObject,AddAction\tVBA118\t8\n",
            encoding="utf-8",
        )

    def write_vba_tables(self):
        columns = "name\tkind\tqualifier\tpage\tsection\tsyntax\ttype\taccess\tvba_name\tobjects\texamples\tsummary\n"
        (self.folder / "vba-members.tsv").write_text(
            columns
            + "Circle\tobject\t\t2453\tobjects\t\t\t\tHMICircle\t\tVBA223\tRepresents the circle\n"
            + "AddAction\tmethod\t\t2278\tmethods\tExpression.AddAction(Type)\t\t\t\tEvent;Actions\tVBA118\tConfigures an action\n"
            + "SourceCode\tproperty\t\t3043\tproperties\t\t\t\t\tScriptInfo\tVBA726\tSource of a script\n"
            + "Radius\tproperty\t\t3000\tproperties\t\t\t\t\tCircle\tVBA1\tRadius in pixels\n"
            + "Activated\tevent\t\t2225\tevents\tDocument_Activated(CancelForwarding As Boolean)\t\t\t\t\tVBA76\tWhen activated\n",
            encoding="utf-8",
        )
        (self.folder / "vba-object-members.tsv").write_text(
            "object\tmember\tkind\tpage\n"
            "Circle\tRadius\tproperty\t3000\nCircle\tBackColor\tproperty\t2699\nCircle\tDelete\tmethod\t2320\n"
            "CircularArc\tRadius\tproperty\t3000\n",
            encoding="utf-8",
        )

    def test_vba_lookup_by_name_vba_name_and_owning_object(self):
        self.write_vba_tables()
        by_name = manual.query(self.args("--vba", "addaction"))
        self.assertEqual(by_name["vba"][0]["syntax"], "Expression.AddAction(Type)")
        by_vba_name = manual.query(self.args("--vba", "HMICircle"))
        self.assertEqual(by_vba_name["vba"][0]["name"], "Circle")
        by_owner = manual.query(self.args("--vba", "scriptinfo", "--kind", "property"))
        self.assertEqual([r["name"] for r in by_owner["vba"]], ["SourceCode"])
        events = manual.query(self.args("--vba", "activ", "--kind", "event"))
        self.assertEqual(events["vba"][0]["page"], "2225")
        # An object page ranks before a property of the same name.
        both = manual.query(self.args("--vba", "circle"))
        self.assertEqual(both["vba"][0]["kind"], "object")

    def test_vba_object_members_by_object_or_vba_name(self):
        self.write_vba_tables()
        result = manual.query(self.args("--vba-object", "circle"))
        self.assertEqual([r["member"] for r in result["object_members"]][:3], ["BackColor", "Delete", "Radius"])
        self.assertEqual(result["object_members"][0]["object"], "Circle")
        alias = manual.query(self.args("--vba-object", "HMICircle", "--kind", "method"))
        self.assertEqual([r["member"] for r in alias["object_members"]], ["Delete"])
        with self.assertRaises(ValueError):
            manual.query(self.args("--api", "x", "--kind", "event"))

    def test_hmigo_lookup_searches_functions_properties_and_enums(self):
        folder = self.folder
        (folder / "vba-editor-functions.tsv").write_text(
            "name\teditor\tpage\tsyntax\tparameters\tenums\texamples\tsummary\n"
            "CreateTag\ttag-management\t3224\tExpression.CreateTag(TagName,TagType)\tTagName (string)\tHMIGO_TAG_TYPE\tHMIGO_003\tCreates a new tag.\n"
            "GetTag\ttag-management\t3228\tExpression.GetTag(TagName)\tTagName (string)\t\tHMIGO_005\tReads a tag.\n",
            encoding="utf-8",
        )
        (folder / "vba-editor-properties.tsv").write_text(
            "editor\tproperty\tenum\taccess\tused_in\tpage\tdescription\n"
            "tag-management\tTagType\tHMIGO_TAG_TYPE\tread\t\t3218\tData type of the tag.\n"
            "tag-management\tTagName\t\tread\t\t3217\tName of the tag\n",
            encoding="utf-8",
        )
        (folder / "vba-editor-enums.tsv").write_text(
            "enum\tvalue\tnumber\tpage\nHMIGO_TAG_TYPE\tTAG_BINARY_TAG\t1\t3218\nHMIGO_TAG_TYPE\tTAG_DATE_TIME\t19\t3218\n",
            encoding="utf-8",
        )
        by_name = manual.query(self.args("--hmigo", "createtag"))
        self.assertEqual([f["name"] for f in by_name["functions"]], ["CreateTag"])
        self.assertEqual(by_name["properties"], [])
        by_enum = manual.query(self.args("--hmigo", "hmigo_tag_type"))
        self.assertEqual([p["property"] for p in by_enum["properties"]], ["TagType"])
        self.assertEqual(len(by_enum["enums"]), 2)
        by_value = manual.query(self.args("--hmigo", "TAG_DATE_TIME"))
        self.assertEqual(by_value["enums"][0]["number"], "19")
        self.assertEqual(manual.query(self.args("--hmigo", "absent"))["status"], "NotFound")
        with self.assertRaises(ValueError):
            manual.query(self.args("--hmigo", "tag", "--kind", "method"))

    def test_cfunc_lookup_ranks_name_before_description_and_filters_section(self):
        (self.folder / "c-functions.tsv").write_text(
            "name\treturn_type\tparameters\tpage\tsection\texample_page\tsummary\n"
            "SetLeft\tBOOL\tLPCTSTR lpszPictureName, LPCTSTR lpszObjectName, long int lLeft\t1689\tinternal: Geometry\t2009\tSets the X value of the framing rectangle\n"
            "GetLeft\tlong int\tLPCTSTR lpszPictureName, LPCTSTR lpszObjectName\t1504\tinternal: Geometry\t1962\tX position of the framing rectangle\n"
            "SetLeftComma\tBOOL\tint x\t1700\tinternal: Miscs\t\tother\n"
            "OpenPicture\tvoid\tPicture PictureName\t1165\tstandard: Graphics\t\tChanges the specified basic picture\n",
            encoding="utf-8",
        )
        exact = manual.query(self.args("--cfunc", "setleft"))
        self.assertEqual([r["name"] for r in exact["functions"]], ["SetLeft", "SetLeftComma"])
        by_description = manual.query(self.args("--cfunc", "framing"))
        self.assertEqual({r["name"] for r in by_description["functions"]}, {"SetLeft", "GetLeft"})
        scoped = manual.query(self.args("--cfunc", "left", "--section", "miscs"))
        self.assertEqual([r["name"] for r in scoped["functions"]], ["SetLeftComma"])
        for options in (("--api", "x", "--section", "Geometry"), ("--find", "x", "--start", "1", "--end", "2", "--section", "Geometry")):
            with self.subTest(options=options), self.assertRaises(ValueError):
                manual.query(self.args(*options))

    def test_member_lookup_ranks_name_before_applies_to_and_object_model_before_attribute(self):
        (self.folder / "vbs-members.tsv").write_text(
            "name\tkind\ttype\taccess\tpage\tapplies_to\tsummary\n"
            "BackColor\tattribute\tLONG\t\t389\t\tcontrol background\n"
            "BackColor\tproperty\t\t\t390\tScreenItem Object\tdefines or returns the background color\n"
            "BackColorTop\tproperty\tLONG\tread/write\t391\tSlider\tcolor of the top part\n"
            "Radius\tproperty\t\t\t677\tCircle;Pie segment\tradius in pixels\n"
            "Write\tmethod\t\t\t1010\t\twrites a tag\n",
            encoding="utf-8",
        )
        result = manual.query(self.args("--member", "backcolor"))
        self.assertEqual([(m["name"], m["kind"]) for m in result["members"]],
                         [("BackColor", "property"), ("BackColor", "attribute"), ("BackColorTop", "property")])
        by_object = manual.query(self.args("--member", "circle"))
        self.assertEqual([m["name"] for m in by_object["members"]], ["Radius"])
        methods = manual.query(self.args("--member", "write", "--kind", "method"))
        self.assertEqual(methods["members"][0]["page"], "1010")
        with self.assertRaises(ValueError):
            manual.query(self.args("--api", "tag", "--kind", "method"))

    def test_type_lookup_by_identifier_and_name(self):
        (self.folder / "vbs-object-types.tsv").write_text(
            "type_id\tobject_type\tgroup\tpage\n"
            "HMIRectangle\tRectangle\tstandard\t191\n"
            "HMIRoundRectangle\tRounded Rectangle\tstandard\t195\n"
            "HMIBar\t3D bar\tsmart\t202\n"
            "HMIBar\tBar\tsmart\t209\n",
            encoding="utf-8",
        )
        exact = manual.query(self.args("--type", "hmirectangle"))
        self.assertEqual([row["page"] for row in exact["types"]][0], "191")
        self.assertEqual(exact["total_matches"], 1)
        shared = manual.query(self.args("--type", "HMIBar"))
        self.assertEqual([row["object_type"] for row in shared["types"]], ["3D bar", "Bar"])
        by_name = manual.query(self.args("--type", "rounded"))
        self.assertEqual(by_name["types"][0]["type_id"], "HMIRoundRectangle")
        with self.assertRaises(ValueError):
            manual.query(self.args("--type", "x", "--area", "vbs-guide"))

    def test_example_ranks_id_then_api_then_title_and_prefers_focused_pages(self):
        self.write_catalog()
        by_id = manual.query(self.args("--example", "vbs104"))
        self.assertEqual([row["page"] for row in by_id["pages"]], ["1012"])
        by_api = manual.query(self.args("--example", "write"))
        self.assertEqual([row["page"] for row in by_api["pages"]], ["1012", "1027"])
        by_title = manual.query(self.args("--example", "addaction method"))
        self.assertEqual([row["page"] for row in by_title["pages"]], ["2278"])

    def test_example_language_filter_and_validation(self):
        self.write_catalog()
        result = manual.query(self.args("--example", "tag", "--lang", "c"))
        self.assertEqual([row["page"] for row in result["pages"]], ["1978"])
        for options in (("--api", "tag", "--lang", "c"), ("--find", "x", "--start", "1", "--end", "2", "--lang", "c")):
            with self.subTest(options=options), self.assertRaises(ValueError):
                manual.query(self.args(*options))

    @patch.object(manual, "PdfReader")
    def test_ops_flag_selects_operations_manual(self, mock_reader_cls):
        mock_reader = Mock()
        mock_reader.pages = [Mock()] * 7
        mock_reader_cls.return_value = mock_reader
        ops_pdf = Path(self.directory.name) / manual.OPERATIONS_MANUAL_NAME
        ops_pdf.touch()
        with patch.object(manual, "MANUALS_DIR", Path(self.directory.name)):
            args = manual.build_parser().parse_args(["--ops", "--info"])
            result = manual.query(args)
            self.assertEqual(result["source"], str(ops_pdf.resolve()))
            self.assertEqual(result["printed_page_offset"], 34)
            self.assertEqual(result["page_count"], 7)

    def test_ops_flag_rejected_with_table_modes(self):
        args = manual.build_parser().parse_args(["--ops", "--api", "tag"])
        with self.assertRaises(ValueError):
            manual.query(args)

    @patch.object(manual, "PdfReader")
    def test_js_v82_flags_select_javascript_manuals(self, mock_reader_cls):
        mock_reader = Mock()
        mock_reader.pages = [Mock()] * 22
        mock_reader_cls.return_value = mock_reader
        js_guide = Path(self.directory.name) / manual.JS_GUIDE_MANUAL_NAME
        js_ref = Path(self.directory.name) / manual.JS_REF_MANUAL_NAME
        js_guide.touch()
        js_ref.touch()
        with patch.object(manual, "MANUALS_DIR", Path(self.directory.name)):
            res_guide = manual.query(manual.build_parser().parse_args(["--js-guide", "--info"]))
            self.assertEqual(res_guide["source"], str(js_guide.resolve()))
            res_ref = manual.query(manual.build_parser().parse_args(["--js-ref", "--info"]))
            self.assertEqual(res_ref["source"], str(js_ref.resolve()))
            self.assertEqual(res_ref["page_count"], 22)

    def test_js_v82_flags_rejected_with_table_modes(self):
        for flag in ("--js-guide", "--js-ref"):
            args = manual.build_parser().parse_args([flag, "--api", "tag"])
            with self.assertRaises(ValueError):
                manual.query(args)

    def test_truncated_pdf_returns_exit_code_2(self):
        bad_pdf = Path(self.directory.name) / "truncated.pdf"
        bad_pdf.write_bytes(b"%PDF-1.7\n1 0 obj\n<<>>\n")
        exit_code = manual.main(["--pdf", str(bad_pdf), "--info"])
        self.assertEqual(exit_code, 2)


if __name__ == "__main__":
    unittest.main()
