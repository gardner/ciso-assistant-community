"""Exercise the NZISM CLI and the workbook-to-YAML conversion together."""

import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

import yaml
from openpyxl import load_workbook

from tools.convert_library_v2 import create_library


class NzismImportTest(unittest.TestCase):
    def convert(self, content, version="4.0", *, zipped=False):
        xml = f"""<xml><chapter title="1. Overview"><section title="1.1. Scope">
            <subsection title="Rationale &amp; Controls">{content}</subsection>
            </section></chapter></xml>"""
        with tempfile.TemporaryDirectory() as directory:
            source = Path(directory) / "nzism.xml"
            if zipped:
                source = source.with_suffix(".xml.zip")
                with ZipFile(source, "w") as archive:
                    archive.writestr("__MACOSX/._nzism.xml", b"metadata")
                    archive.writestr("nzism.xml", xml)
            else:
                source.write_text(xml, encoding="utf-8")

            script = Path(__file__).with_name("prep_nzism.py")
            subprocess.run(
                [sys.executable, script, source.name, directory, version, "DEFEND"],
                check=True,
            )
            major = version.removeprefix("v").split(".")[0]
            workbook = source.with_name(f"nzism-{major}.xlsx")
            output = workbook.with_suffix(".yaml")
            create_library(workbook, output)
            library = yaml.safe_load(output.read_text(encoding="utf-8"))
            return library, load_workbook(workbook)

    def test_v4_zip_keeps_controls_in_order_and_defines_their_groups(self):
        library, workbook = self.convert(
            """<block title="Example">
              <paragraph title="1.1.1.R.01."><![CDATA[<p>Guidance.</p>]]></paragraph>
              <paragraph title="1.1.1.C.01." classification="All Classifications"
                         compliance="May" cid="7796"><![CDATA[
                <p>Agencies <strong>MAY</strong> use A &amp; B.</p>
              ]]></paragraph>
            </block>
            <paragraph title="1.1.2.C.01" classification="Unclassified/In-Confidence, Restricted/Sensitive"
                       compliance="Must Not" cid="123">A second control.</paragraph>""",
            zipped=True,
        )
        self.assertEqual(library["urn"], "urn:defend:risk:library:nzism-v4")
        self.assertEqual(library["ref_id"], "NZISM-v4")
        framework = library["objects"]["frameworks"][0]
        self.assertEqual(framework["ref_id"], library["ref_id"])
        self.assertEqual([s["score"] for s in framework["scores_definition"]], [0, 1])
        nodes = framework["requirement_nodes"]
        self.assertEqual([n["depth"] for n in nodes], [1, 2, 3, 4, 5, 5, 4])
        rationale, may, must_not = nodes[-3:]
        self.assertFalse(rationale["assessable"])
        self.assertEqual(may["parent_urn"], nodes[3]["urn"])
        self.assertEqual(must_not["parent_urn"], nodes[2]["urn"])
        self.assertEqual(may["ref_id"], "1.1.1.C.01")
        self.assertIn("CID: 7796", may["name"])
        self.assertEqual(may["description"], "Agencies MAY use A & B.")
        groups = {
            g["ref_id"]: g["name"]
            for g in framework["implementation_groups_definition"]
        }
        for ref_id in groups:
            self.assertRegex(ref_id, r"^[a-zA-Z0-9._-]+$")
        self.assertTrue(may["assessable"])
        self.assertTrue(must_not["assessable"])
        self.assertEqual(
            [groups[key] for key in may["implementation_groups"]],
            ["All Classifications - MAY"],
        )
        self.assertEqual(
            [groups[key] for key in must_not["implementation_groups"]],
            [
                "Unclassified/In-Confidence - MUST NOT",
                "Restricted/Sensitive - MUST NOT",
            ],
        )
        self.assertEqual((framework["min_score"], framework["max_score"]), (0, 1))
        markers = [row[0] for row in workbook["requirements_content"].values]
        self.assertEqual(markers[-3:], [None, "x", "x"])

    def test_plain_xml_retains_v3_identity(self):
        library, _ = self.convert(
            '<paragraph title="1.1.1.C.01." classification="All Classifications" '
            'compliance="Must" cid="127">A requirement.</paragraph>',
            version="3.9",
        )
        self.assertEqual(library["urn"], "urn:defend:risk:library:nzism-v3")
        self.assertEqual(library["version"], 3)
        self.assertEqual(library["ref_id"], "NSIZM-v3")
        node = library["objects"]["frameworks"][0]["requirement_nodes"][-1]
        self.assertEqual(node["implementation_groups"], ["All Classifications - MUST"])

    def test_glossary_text_survives_the_excel_cell_limit(self):
        entries = [f"Term {i} with a long definition" for i in range(1500)]
        rows = "".join(f"<tr><td>{entry}</td></tr>" for entry in entries)
        library, _ = self.convert(
            f'<paragraph title="1.1.1."><![CDATA[<table>{rows}</table>]]></paragraph>'
        )
        nodes = library["objects"]["frameworks"][0]["requirement_nodes"][3:]
        self.assertEqual(nodes[0]["ref_id"], "1.1.1")
        self.assertFalse(any(n["assessable"] for n in nodes))
        self.assertEqual(
            "\n".join(n["description"] for n in nodes).splitlines(), entries
        )

    def test_table_markers_and_standalone_figures_survive_text_conversion(self):
        library, _ = self.convert(
            """<paragraph title="1.1.1."><![CDATA[
                <table><tr><td>Example</td><td><img alt="Bullet marker"></td><td></td></tr></table>
            ]]></paragraph>
            <paragraph title="1.1.2."><![CDATA[<img src="data:image/png;base64,AAAA" alt="">]]></paragraph>""",
            version="v4",
        )
        table, figure = library["objects"]["frameworks"][0]["requirement_nodes"][-2:]
        self.assertEqual(table["description"], "Example | • |")
        self.assertIn("1.1.2", figure["description"])
        self.assertNotIn("base64", figure["description"])
