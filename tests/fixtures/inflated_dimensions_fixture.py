"""Synthetic XLSX builders for independent DC-CORE-002 regression."""

import re
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile
from openpyxl import Workbook

def styled(sheet, row, column):
    sheet.cell(row, column).number_format = "0.00"


def base_sheet(sheet):
    for coordinate, value in (("A1", "Concepto"), ("B1", "Cantidad"),
                              ("A2", "Dato ficticio"), ("B2", 3)):
        sheet[coordinate] = value


def make_case(name, path):
    book = Workbook()
    sheet = book.active
    sheet.title = "Sintetica"
    if name in ("inflated", "control"):
        sheet.title = "Hoja1"
        for index in range(3801):
            row, col = divmod(index, 21)
            if index < 3523:
                sheet.cell(row + 1, col + 1, index + 1)
            else:
                styled(sheet, row + 1, col + 1)
        sheet = book.create_sheet("Hoja2")
        for col in range(1, 22):
            sheet.cell(1, col, "Campo %02d" % col)
        for col in range(1, 14):
            sheet.cell(2, col, col)
        if name == "inflated":
            for col in range(22, 16382):
                styled(sheet, 1, col)
            styled(sheet, 2, 14)
    elif name == "excess_styled_scaled":
        for col in range(1, 66):
            styled(sheet, 1, col)
    else:
        base_sheet(sheet)
        if name in ("far_blank", "beyond_excel_blank"):
            styled(sheet, 2, 16384)
        elif name in ("far_value", "far_hidden"):
            sheet["XFD2"] = 7
        elif name in ("far_formula", "declared_understates"):
            sheet["XFD2"] = "=0"  # Inert marker, never evaluated.
        elif name == "far_error":
            sheet["XFD2"] = "#DIV/0!"
            sheet["XFD2"].data_type = "e"
        if name == "far_hidden":
            sheet.row_dimensions[2].hidden = True
            sheet.column_dimensions["XFD"].hidden = True
    book.save(path)
    book.close()
    # Rewrite only newly generated synthetic ZIP parts, never an existing input.
    if name in ("declared_overstates", "declared_understates", "beyond_excel_blank"):
        with ZipFile(path) as archive:
            parts = [(i, archive.read(i.filename)) for i in archive.infolist()]
        rewritten = []
        for info, data in parts:
            if info.filename == "xl/worksheets/sheet1.xml":
                if name == "beyond_excel_blank":
                    data = data.replace(b"XFD2", b"XFE2")
                else:
                    dimension = b"A1:XFA2" if name == "declared_overstates" else b"A1:B2"
                    data, count = re.subn(rb'<dimension ref="[^"]+"',
                                         b'<dimension ref="' + dimension + b'"', data)
                    assert count == 1
            rewritten.append((info, data))
        with ZipFile(path, "w", ZIP_DEFLATED) as archive:
            for info, data in rewritten:
                archive.writestr(info, data)


def make_xml_case(path, cell_xml=None, structure_xml="", duplicate=False, row_override=None,
                  workbook_extra="", near_cell_xml=None, worksheet_namespace=None, workbook_view_extra=""):
    """Generate own workbook then alter only its synthetic worksheet XML."""
    make_case("far_blank", path)
    with ZipFile(path) as archive:
        parts = [(i, archive.read(i.filename)) for i in archive.infolist()]
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        for info, data in parts:
            if info.filename == "xl/workbook.xml" and workbook_view_extra:
                assert b'</bookViews>' in data
                data = data.replace(b'</bookViews>', workbook_view_extra.encode("utf-8") + b'</bookViews>')
            if info.filename == "xl/workbook.xml" and workbook_extra:
                data, count = re.subn(rb'<definedNames(?:\s*/>|>.*?</definedNames>)',
                                      lambda _: workbook_extra.encode("utf-8"), data)
                assert count <= 1
                if not count:
                    data = data.replace(b'</workbook>', workbook_extra.encode("utf-8") + b'</workbook>')
            if info.filename == "xl/worksheets/sheet1.xml":
                if near_cell_xml is not None:
                    data, count = re.subn(rb'<c r="A1"[^>]*(?:/>|>.*?</c>)',
                                          lambda _: near_cell_xml.encode("utf-8"), data)
                    assert count == 1
                if worksheet_namespace is not None:
                    data = data.replace(b'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',
                                        ('xmlns="%s"' % worksheet_namespace).encode("utf-8"))
                pattern = rb'<c r="XFD2"[^>]*(?:/>|>.*?</c>)'
                original = re.search(pattern, data)
                assert original is not None
                replacement = original[0] if cell_xml is None else cell_xml.encode("utf-8")
                if duplicate:
                    replacement += replacement
                data, count = re.subn(pattern, lambda _: replacement, data)
                assert count == 1
                if row_override is not None:
                    data = data.replace(b'<row r="2">', ('<row r="%s">' % row_override).encode())
                if structure_xml:
                    data = data.replace(b'</worksheet>', structure_xml.encode("utf-8") + b'</worksheet>')
            archive.writestr(info, data)
    return path


def make_cross_sheet_case(path):
    """A second sheet references a first-sheet formatted empty cell via unknown metadata."""
    book = Workbook()
    sheet = book.active
    sheet.title = "Sintetica"
    base_sheet(sheet)
    sheet["XFD2"].number_format = "0.00"
    second = book.create_sheet("Secondary")
    second["A1"] = "Synthetic marker"
    book.save(path)
    book.close()
    with ZipFile(path) as archive:
        parts = [(i, archive.read(i.filename)) for i in archive.infolist()]
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        for info, data in parts:
            if info.filename == "xl/worksheets/sheet2.xml":
                cell = (b'<c r="A1" t="inlineStr"><is><t>Synthetic marker</t></is>'
                        b'<extLst><foreign:marker xmlns:foreign="urn:synthetic" '
                        b'ref="Sintetica!XFD2"/></extLst></c>')
                data, count = re.subn(rb'<c r="A1"[^>]*(?:/>|>.*?</c>)', lambda _: cell, data)
                assert count == 1
            archive.writestr(info, data)
    return path


def main():
    import argparse

    parser = argparse.ArgumentParser(description="Generate only synthetic DC-CORE-002 fixtures.")
    parser.add_argument("--output", required=True, type=Path, help="New directory; existing paths are rejected")
    args = parser.parse_args()
    args.output.mkdir(parents=True, exist_ok=False)
    cases = ("inflated", "control", "far_blank", "far_value", "far_formula", "far_error", "far_hidden",
             "declared_overstates", "declared_understates", "excess_styled_scaled", "beyond_excel_blank")
    for name in cases:
        make_case(name, args.output / (name + ".xlsx"))
    print("Generated 11 synthetic fixtures without evaluating formulas.")
    print("excess_styled_scaled uses max_celdas=64 in the automated regression.")


if __name__ == "__main__":
    main()
