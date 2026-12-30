"""Build a CISO Assistant v2 workbook from an NZISM XML export or its ZIP."""

import argparse
import re
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from bs4 import BeautifulSoup
from defusedxml import ElementTree
from openpyxl import Workbook

EXCEL_CELL_LIMIT = 32_767

# Keep the full list of published v3 group IDs so saved audit selections still match.
V3_GROUPS = [
    f"{classification} - {compliance}"
    for classification in (
        "All Classifications",
        "Unclassified/In-Confidence",
        "Restricted/Sensitive",
        "Confidential",
        "Secret",
        "Top Secret",
    )
    for compliance in ("MUST", "MUST NOT", "SHOULD", "SHOULD NOT")
]

COPYRIGHT = """Except where specifically noted, all material on this site is © Crown copyright.

You can reproduce Crown copyright material free of charge without requiring specific permission, provided that the material is reproduced accurately and on the condition that the source of the material and its copyright status are acknowledged.

This licence does not apply to any logos, emblems and trade marks on the website or to the website’s design elements or to any photography and imagery. Those items may not be used without our express permission.

The permission to reproduce Crown copyright protected material does not extend to any material on this site that is identified as being the copyright of a third party. Authorisation to reproduce such material must be obtained from the copyright holders concerned.

The NZISM is licensed under the Creative Commons Attribution 4.0 New Zealand licence, available at https://creativecommons.org/licenses/by/4.0/(external link). You are free to copy, distribute, and adapt the work, as long as you attribute the work and abide by any other licence terms. For the avoidance of doubt, this means this licence applies only to material as set out in the NZISM."""


def read_manual(path: Path):
    if path.suffix.lower() != ".zip":
        return ElementTree.parse(path).getroot()

    with ZipFile(path) as archive:
        # Finder adds a second, non-XML file named __MACOSX/._nzism.xml.
        members = [
            name
            for name in archive.namelist()
            if name.lower().endswith(".xml")
            and "__MACOSX" not in Path(name).parts
            and not Path(name).name.startswith("._")
        ]
        if len(members) != 1:
            raise ValueError(
                f"Expected one NZISM XML file in {path}, found {len(members)}"
            )
        with archive.open(members[0]) as source:
            return ElementTree.parse(source).getroot()


def table_text(table) -> str:
    """Repeat shared values so each row still makes sense as plain text."""
    rows = table.find_all("tr")
    grid = [{} for _ in rows]
    for index, row in enumerate(rows):
        column = 0
        for cell in row.find_all(["td", "th"]):
            while column in grid[index]:
                column += 1
            value = cell.get_text().strip()
            classes = cell.get("class", [])
            if not value and index and "table-control-cell-merge-up" in classes:
                value = grid[index - 1].get(column, "")
            elif not value and any(c.startswith("table-cell-") for c in classes):
                # The gateway tables include an extra colour swatch beside the label.
                value = None
            for target in grid[index : index + int(cell.get("rowspan", 1))]:
                target[column] = value
            column += int(cell.get("colspan", 1))

    return "\n".join(
        " | ".join(row[c] for c in sorted(row) if row[c] is not None) for row in grid
    )


def paragraph_text(html: str, ref_id: str) -> str:
    """Keep table rows and list items separate without breaking inline markup."""
    soup = BeautifulSoup(html, "lxml")
    # Some tables use small images to mark which columns apply.
    for marker in soup.find_all("img", alt="Bullet marker"):
        marker.replace_with("•")
    for tag in soup.find_all(["p", "br", "li", "div"]):
        tag.insert_after("\n")
    for table in soup.find_all("table"):
        table.replace_with("\n" + table_text(table) + "\n")

    lines = (" ".join(line.split()) for line in soup.get_text().splitlines())
    text = "\n".join(line for line in lines if line)
    if not text and soup.img:
        return soup.img.get("alt") or f"See the figure in NZISM paragraph {ref_id}."
    return text


def description_parts(text: str):
    # openpyxl silently truncates long cells. Split the glossary between entries.
    while len(text) > EXCEL_CELL_LIMIT:
        end = text.rfind("\n", 0, EXCEL_CELL_LIMIT + 1)
        if end <= 0:
            end = EXCEL_CELL_LIMIT
        yield text[:end]
        text = text[end:].lstrip("\n")
    yield text


def write_paragraph(sheet, paragraph, depth, group_ids):
    ref_id = paragraph.attrib["title"].strip().removesuffix(".")
    compliance = paragraph.get("compliance", "").strip()
    classification = paragraph.get("classification", "").strip()
    name = ""
    if cid := paragraph.get("cid"):
        name = f"Control - {classification} - {compliance} [CID: {cid}]"

    assigned = []
    if compliance:
        labels = [
            f"{item.strip()} - {compliance.upper()}"
            for item in classification.split(",")
            if item.strip()
        ] or [compliance.upper()]
        for label in labels:
            # New group IDs must satisfy the v2 checker's ref_id rules.
            group_id = group_ids.setdefault(
                label, re.sub(r"[^a-z0-9]+", "-", label.lower())
            )
            assigned.append(group_id)

    parts = description_parts(paragraph_text("".join(paragraph.itertext()), ref_id))
    sheet.append(
        [
            "x" if compliance else "",
            depth,
            ref_id,
            name,
            next(parts),
            ",".join(assigned),
        ]
    )
    for part in parts:
        sheet.append(["", depth + 1, "", f"{ref_id} (continued)", part, ""])


def write_requirements(sheet, parent, depth, group_ids):
    for element in parent:
        if element.tag == "paragraph":
            write_paragraph(sheet, element, depth, group_ids)
            continue
        title = element.attrib["title"].strip()
        if element.tag in ("chapter", "section"):
            ref_id, name = title.split(maxsplit=1)
            sheet.append(["", depth, ref_id.removesuffix("."), name])
        elif element.tag == "subsection":
            sheet.append(["", depth, "", title])
        elif element.tag == "block":
            sheet.append(["", depth, "", "", title])
        else:
            raise ValueError(f"Unexpected NZISM element: {element.tag}")
        write_requirements(sheet, element, depth + 1, group_ids)


def build_workbook(manual, major_version: str, packager: str) -> Workbook:
    if manual.find("chapter") is None:
        raise ValueError("No NZISM chapters found")

    workbook = Workbook()
    library = workbook.active
    library.title = "library_meta"
    framework = workbook.create_sheet("requirements_meta")
    prefix = f"urn:{packager.lower()}:risk"
    suffix = f"nzism-v{major_version}"
    is_v3 = major_version == "3"
    # Keep the original spelling for the published v3 library.
    ref_id = "NSIZM-v3" if is_v3 else f"NZISM-v{major_version}"

    library.append(["type", "library"])
    library.append(["urn", f"{prefix}:library:{suffix}"])
    # The library revision is independent of the NZISM edition.
    library.append(["version", 3 if is_v3 else 1])
    library.append(["locale", "en"])
    framework.append(["type", "framework"])
    framework.append(["base_urn", f"{prefix}:req_node:{suffix}"])
    framework.append(["urn", f"{prefix}:framework:{suffix}"])
    for sheet in (library, framework):
        sheet.append(["ref_id", ref_id])
        sheet.append(["name", f"NZISM v{major_version}"])
        sheet.append(
            ["description", f"New Zealand Information Security Manual v{major_version}"]
        )
    library.append(["copyright", COPYRIGHT])
    library.append(
        ["provider", "New Zealand Government Communications Security Bureau"]
    )
    library.append(["packager", packager])
    # The published v3 framework uses the loader's default score bounds.
    if not is_v3:
        framework.append(["min_score", 0])
        framework.append(["max_score", 1])
    framework.append(["scores_definition", "scores"])
    framework.append(["implementation_groups_definition", "implementation_groups"])

    requirements = workbook.create_sheet("requirements_content")
    requirements.append(
        [
            "assessable",
            "depth",
            "ref_id",
            "name",
            "description",
            "implementation_groups",
        ]
    )
    group_ids = {label: label for label in V3_GROUPS} if is_v3 else {}
    write_requirements(requirements, manual, 1, group_ids)

    for key in ("scores", "implementation_groups"):
        meta = workbook.create_sheet(f"{key}_meta")
        meta.append(["type", key])
        meta.append(["name", key])
    scores = workbook.create_sheet("scores_content")
    scores.append(["score", "name", "description"])
    scores.append([0, "Non Compliant", ""])
    scores.append([1, "Compliant", ""])

    definitions = workbook.create_sheet("implementation_groups_content")
    definitions.append(["ref_id", "name", "description"])
    labels = group_ids if is_v3 else sorted(group_ids)
    for label in labels:
        definitions.append([group_ids[label], label, ""])
    return workbook


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("filename", help="NZISM XML file or ZIP archive")
    parser.add_argument("folderpath", type=Path, help="Input and output directory")
    parser.add_argument("version", help="NZISM edition, e.g. 4.0")
    parser.add_argument("packager", nargs="?", default="DEFEND")
    args = parser.parse_args()

    major_version = args.version.lower().removeprefix("v").split(".")[0]
    if not major_version.isdecimal():
        parser.error("Expected an NZISM edition such as 4, 4.0 or v4")
    source = args.folderpath / args.filename
    destination = args.folderpath / f"nzism-{major_version}.xlsx"
    workbook = build_workbook(read_manual(source), major_version, args.packager)
    # Replace only after a complete save, on the same filesystem as the destination.
    with TemporaryDirectory(dir=destination.parent) as staging:
        temporary = Path(staging) / destination.name
        workbook.save(temporary)
        temporary.replace(destination)
    print(f"Generated {destination}")


if __name__ == "__main__":
    main()
