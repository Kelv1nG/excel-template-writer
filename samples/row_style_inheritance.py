"""Show how height-only and explicitly styled rows interact with a column fill."""

from __future__ import annotations

from copy import copy
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils.indexed_list import IndexedList

from excel_template_writer.xlsx import render_workbook
from samples._common import WHITE, atomic_save, sample_paths

TEMPLATE_PATH, OUTPUT_PATH = sample_paths("row_style_inheritance")


def build_template(path: Path = TEMPLATE_PATH) -> Path:
    """Build a white column crossed by a height-only row and a no-fill row.

    Args:
        path: Destination for the template workbook.
    """

    workbook = Workbook()
    font = Font(name="Arial", size=14)
    # Customize font zero so openpyxl can author an unstyled row in the template.
    # The renderer will register Arial under a nonzero font index in the output.
    workbook._fonts = IndexedList([font])
    normal = workbook._named_styles[0]
    normal.font = copy(font)
    no_fill = copy(normal)
    no_fill.name = "Row no fill"
    no_fill.builtinId = None
    workbook.add_named_style(no_fill)
    sheet = workbook.active
    sheet.title = "Row style inheritance"
    sheet.sheet_view.showGridLines = True
    sheet["A1"] = "{{ title }}"
    sheet["A2"] = "Height only. B2 inherits the white fill."
    sheet["A3"] = "Explicit no fill. B3 shows gridlines."
    sheet.column_dimensions["A"].width = 48
    sheet.column_dimensions["B"].width = 22
    sheet.column_dimensions["B"].fill = PatternFill("solid", fgColor=WHITE)
    sheet.row_dimensions[2].height = 27
    sheet.row_dimensions[3].height = 30
    sheet.row_dimensions[3]._style = copy(no_fill.as_tuple())
    result = atomic_save(workbook, path)
    workbook.close()
    return result


def render_sample(template_path: Path = TEMPLATE_PATH, output_path: Path = OUTPUT_PATH) -> Path:
    """Render the sample and verify formatting at the two blank intersections.

    Args:
        template_path: Source template workbook.
        output_path: Destination for the rendered workbook.
    """

    render_workbook(template_path, output_path, {"title": "Row style inheritance"})
    for path in (template_path, output_path):
        with ZipFile(path) as archive:
            xml = ElementTree.fromstring(archive.read("xl/worksheets/sheet1.xml"))
        height_only = xml.find(".//{*}row[@r='2']")
        assert height_only is not None and height_only.get("customHeight") == "1"
        assert "customFormat" not in height_only.attrib and "s" not in height_only.attrib
        no_fill = xml.find(".//{*}row[@r='3']")
        assert no_fill is not None and no_fill.get("customFormat") == "1"
        assert "s" in no_fill.attrib
        assert height_only.find("{*}c[@r='B2']") is None
        assert no_fill.find("{*}c[@r='B3']") is None

    workbook = load_workbook(output_path)
    try:
        sheet = workbook.active
        assert sheet["A1"].value == "Row style inheritance"
        assert sheet.sheet_view.showGridLines is True
        assert sheet.column_dimensions["B"].fill.patternType == "solid"
        assert sheet.column_dimensions["B"].fill.fgColor.rgb == WHITE
        assert sheet.row_dimensions[2].height == 27
        assert sheet.row_dimensions[3].height == 30
        assert sheet.row_dimensions[3].fill.patternType is None
    finally:
        workbook.close()
    return output_path


def main() -> None:
    """Generate the template and its verified render."""

    output = render_sample(build_template())
    print(f"Generated {TEMPLATE_PATH.name} and {output.name}")


if __name__ == "__main__":
    main()
