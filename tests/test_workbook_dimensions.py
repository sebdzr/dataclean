"""Independent acceptance for safe inspector handling of formatted empty cells."""

import hashlib
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile
from defusedxml import ElementTree as ET
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(Path(__file__).parent / "fixtures"))
from inflated_dimensions_fixture import make_case, make_xml_case, make_cross_sheet_case
import workbook_inspector
from workbook_inspector import inspeccionar_libro
from xlsx_reader import LIMITES, _inspeccionar_paquete, leer_xlsx
from inventory_engine import procesar_inventario

NS = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


class WorkbookDimensionsTests(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(prefix="dataclean-dimensions-qa-")
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name)

    def case(self, name):
        path = self.folder / (name + ".xlsx")
        make_case(name, path)
        return path

    def inspect(self, path, *, accepted=True, limits=None):
        before = sha(path)
        files = set(self.folder.iterdir())
        try:
            if accepted:
                return inspeccionar_libro(path, limites=limits)
            with self.assertRaises(ValueError):
                inspeccionar_libro(path, limites=limits)
        finally:
            self.assertEqual(sha(path), before)
            self.assertEqual(set(self.folder.iterdir()), files)

    def test_inflated_accepts_exact_diagnostic_shape_without_dense_output(self):
        path = self.case("inflated")
        with ZipFile(path) as archive:
            for member, registered in (("sheet1.xml", 3801), ("sheet2.xml", 16395)):
                root = ET.fromstring(archive.read("xl/worksheets/" + member))
                self.assertEqual(len(root.findall("s:sheetData/s:row/s:c", NS)), registered)
        result = self.inspect(path)
        self.assertEqual(result["conteos"]["celdas_con_contenido"], 3557)
        self.assertEqual([(s["dimension_declarada"], s["dimension_contenido"], s["celdas_con_contenido"])
                          for s in result["hojas"]],
                         [("A1:U181", "A1:U168", 3523), ("A1:XFA2", "A1:U2", 34)])

    def test_control_accepts_unchanged_content(self):
        result = self.inspect(self.case("control"))
        self.assertEqual(result["conteos"]["hojas"], 2)
        self.assertEqual(result["conteos"]["celdas_con_contenido"], 3557)

    def test_far_blank_accepts_but_is_not_reported_as_content(self):
        sheet = self.inspect(self.case("far_blank"))["hojas"][0]
        self.assertEqual(sheet["dimension_declarada"], "A1:XFD2")
        self.assertEqual(sheet["dimension_contenido"], "A1:B2")
        self.assertEqual(sheet["celdas_con_contenido"], 4)
        self.assertEqual(sheet["errores"], [])

    def test_far_value_rejects_without_partial_results(self):
        self.inspect(self.case("far_value"), accepted=False)

    def test_far_formula_rejects_without_evaluation(self):
        self.inspect(self.case("far_formula"), accepted=False)

    def test_far_error_rejects(self):
        self.inspect(self.case("far_error"), accepted=False)

    def test_far_hidden_content_rejects(self):
        self.inspect(self.case("far_hidden"), accepted=False)

    def test_declared_overstates_accepts_actual_content(self):
        sheet = self.inspect(self.case("declared_overstates"))["hojas"][0]
        self.assertEqual(sheet["dimension_declarada"], "A1:XFA2")
        self.assertEqual(sheet["dimension_contenido"], "A1:B2")
        self.assertEqual(sheet["celdas_con_contenido"], 4)

    def test_declared_understates_cannot_hide_distant_formula(self):
        self.inspect(self.case("declared_understates"), accepted=False)

    def test_excess_styled_scaled_keeps_physical_record_quota(self):
        self.inspect(self.case("excess_styled_scaled"), accepted=False, limits={"max_celdas": 64})
        # Far cells omitted from semantic output must still count physically.
        self.inspect(self.case("far_blank"), accepted=False, limits={"max_celdas": 4})

    def test_beyond_excel_blank_rejects(self):
        self.inspect(self.case("beyond_excel_blank"), accepted=False)

    def test_empty_result_and_shared_formulas_never_count_as_empty_format(self):
        cells = [
            '<c r="XFD2" s="1" t="str"><f>""</f><v></v></c>',
            '<c r="XFD2" s="1"><f/><v/></c>',
            '<c r="XFD2" s="1"><f t="shared" si="0"/><v/></c>',
            '<c r="XFD2" s="1"><f t="shared" si="0"/></c>',
        ]
        for i, cell in enumerate(cells):
            with self.subTest(cell=cell):
                path = make_xml_case(self.folder / ("formula%d.xlsx" % i), cell)
                self.inspect(path, accepted=False)
        for i, formula in enumerate((
            '<f t="array" ref="A1:XFD2">0</f>',
            '<f t="shared" si="0" ref="A1:XFD2">0</f>',
            '<f t="dataTable" ref="A1:B2" r1="XFD2" r2="A2">0</f>',
        )):
            with self.subTest(near_formula=formula):
                path = make_xml_case(self.folder / ("near_formula%d.xlsx" % i),
                                     near_cell_xml='<c r="A1">' + formula + '<v>0</v></c>')
                self.inspect(path, accepted=False)
        near_empty = make_xml_case(self.folder / "near_empty_result.xlsx", near_cell_xml=(
            '<c r="A1" t="str"><f>""</f><v/></c>'))
        sheet = self.inspect(near_empty)["hojas"][0]
        self.assertEqual([f["coordenada"] for f in sheet["formulas"]], ["A1"])
        self.assertEqual(sheet["celdas_con_contenido"], 4)

    def test_ambiguous_cells_never_count_as_empty_format(self):
        cells = [
            '<c r="XFD2" s="1"><v/></c>',
            '<c r="XFD2" s="1"><v>0</v></c>',
            '<c r="XFD2" s="1"><is/></c>',
            '<c r="XFD2" s="1" t="inlineStr"><is><t> </t></is></c>',
            '<c r="XFD2" s="1" t="s"><v>0</v></c>',
            '<c r="XFD2" s="1" t="str"/>',
            '<c r="XFD2" s="1" t="e"/>',
            '<c r="XFD2" s="1" t="b"><v>0</v></c>',
            '<c r="XFD2" s="1">DIRECT TEXT</c>',
            '<c r="XFD2" s="1" cm="0"/>',
            '<c r="XFD2" s="1"><extLst/></c>',
            '<c r="XFD2" s="bad"/>',
            '<c r="XFD2" s="-1"/>',
            '<foreign:c xmlns:foreign="urn:synthetic" r="XFD2" s="1"/>',
        ]
        for i, cell in enumerate(cells):
            with self.subTest(cell=cell):
                path = make_xml_case(self.folder / ("ambiguous%d.xlsx" % i), cell)
                self.inspect(path, accepted=False)
        for i, near in enumerate((
            '<c r="A1" t="e"/>', '<c r="A1" t="e"><v/></c>',
            '<c r="A1"><v>0</v><v>1</v></c>',
            '<c r="A1"><f>0</f><f>1</f><v>0</v></c>',
            '<c r="A1" t="inlineStr"><is><t>A</t></is><is><t>B</t></is></c>',
            '<c r="A1" t="inlineStr"><is><t>A</t></is><v>1</v></c>',
        )):
            with self.subTest(near_error=near):
                path = make_xml_case(self.folder / ("near_error%d.xlsx" % i), near_cell_xml=near)
                self.inspect(path, accepted=False)

    def test_blank_duplicates_and_inconsistent_coordinates_reject(self):
        duplicate = make_xml_case(self.folder / "duplicate.xlsx", duplicate=True)
        self.inspect(duplicate, accepted=False)
        duplicate_near = make_xml_case(self.folder / "duplicate_near.xlsx", (
            '<c r="C2" s="1"/><c r="C2" s="1"/><c r="XFD2" s="1"/>'))
        self.inspect(duplicate_near, accepted=False)
        mismatch = make_xml_case(self.folder / "mismatch.xlsx", '<c r="XFD3" s="1"/>')
        self.inspect(mismatch, accepted=False)
        malformed = make_xml_case(self.folder / "malformed.xlsx", '<c r="XFD0" s="1"/>')
        self.inspect(malformed, accepted=False)
        row_invalid = make_xml_case(self.folder / "row_invalid.xlsx", row_override="0")
        self.inspect(row_invalid, accepted=False)

    def test_relevant_distant_structures_are_not_hidden_by_blank_exception(self):
        structures = [
            '<mergeCells count="1"><mergeCell ref="XFD2:XFD3"/></mergeCells>',
            '<hyperlinks><hyperlink ref="XFD2" location="Sintetica!A1"/></hyperlinks>',
            '<dataValidations count="1"><dataValidation sqref="XFD2" type="whole"><formula1>0</formula1></dataValidation></dataValidations>',
            '<conditionalFormatting sqref="XFD2"><cfRule type="expression" priority="1"><formula>0</formula></cfRule></conditionalFormatting>',
            '<autoFilter ref="A1:XFD2"/>',
            '<tableParts count="1"><tablePart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rSynthetic"/></tableParts>',
            '<extLst><ext uri="synthetic-marker"/></extLst>',
        ]
        for i, xml in enumerate(structures):
            with self.subTest(structure=xml):
                path = make_xml_case(self.folder / ("structure%d.xlsx" % i), structure_xml=xml)
                self.inspect(path, accepted=False)
        names = make_xml_case(self.folder / "defined_name.xlsx", workbook_extra=(
            '<definedNames><definedName name="SyntheticFar">Sintetica!$XFD$2</definedName></definedNames>'))
        self.inspect(names, accepted=False)
        workbook_extension = make_xml_case(self.folder / "workbook_extension.xlsx", workbook_extra=(
            '<extLst><foreign:marker xmlns:foreign="urn:synthetic" ref="Sintetica!XFD2"/></extLst>'))
        self.inspect(workbook_extension, accepted=False)
        nested_workbook_extension = make_xml_case(self.folder / "nested_workbook_extension.xlsx", workbook_view_extra=(
            '<extLst><foreign:marker xmlns:foreign="urn:synthetic" ref="Sintetica!XFD2"/></extLst>'))
        self.inspect(nested_workbook_extension, accepted=False)
        comment = self.case("far_blank")
        book = load_workbook(comment)
        book.active["XFD2"].comment = Comment("Synthetic note", "Fixture")
        book.save(comment)
        book.close()
        self.inspect(comment, accepted=False)
        for i, near in enumerate((
            '<c r="A1" t="inlineStr"><is><t>Concepto</t></is><extLst><foreign:marker xmlns:foreign="urn:synthetic" ref="XFD2"/></extLst></c>',
            '<c r="A1" t="inlineStr"><is><t>Concepto</t></is><foreign:marker xmlns:foreign="urn:synthetic" ref="XFD2"/></c>',
        )):
            with self.subTest(near_structure=near):
                path = make_xml_case(self.folder / ("near_structure%d.xlsx" % i), near_cell_xml=near)
                self.inspect(path, accepted=False)
        namespace = make_xml_case(self.folder / "worksheet_namespace.xlsx", worksheet_namespace="urn:synthetic")
        self.inspect(namespace, accepted=False)
        cross = make_cross_sheet_case(self.folder / "cross_sheet_metadata.xlsx")
        self.inspect(cross, accepted=False)

    def test_in_range_findings_survive_accepted_distant_formatting(self):
        path = self.folder / "findings.xlsx"
        book = Workbook()
        sheet = book.active
        for ref, value in (("A1", "Concepto"), ("B1", "Cantidad"), ("A2", 1), ("B2", 2),
                           ("C3", "=0"), ("D3", "#DIV/0!"), ("A4", "Titulo")):
            sheet[ref] = value
        sheet["D3"].data_type = "e"
        sheet.row_dimensions[2].hidden = True
        sheet.column_dimensions["B"].hidden = True
        sheet.merge_cells("A4:B4")
        sheet["XFD2"].number_format = "0.00"
        book.save(path)
        book.close()
        actual = self.inspect(path)["hojas"][0]
        self.assertEqual(actual["dimension_contenido"], "A1:D4")
        self.assertEqual(actual["celdas_con_contenido"], 7)
        self.assertEqual([f["coordenada"] for f in actual["formulas"]], ["C3"])
        self.assertEqual(actual["errores"], [{"coordenada": "D3", "valor": "#DIV/0!"}])
        self.assertEqual(actual["filas_ocultas"], [{"fila": 2, "coordenadas": ["A2", "B2"]}])
        self.assertEqual(actual["columnas_ocultas"], [{"columna": "B", "coordenadas": ["B1", "B2"]}])
        self.assertEqual(actual["combinadas"], ["A4:B4"])

    def test_tabular_reader_inventory_and_default_preflight_remain_strict(self):
        path = self.case("far_blank")
        with path.open("rb") as stream:
            with self.assertRaisesRegex(ValueError, "Hoja excede"):
                _inspeccionar_paquete(stream, LIMITES)
        with self.assertRaisesRegex(ValueError, "Hoja excede"):
            leer_xlsx(path, "Sintetica", ["Concepto", "Cantidad"])
        with self.assertRaisesRegex(ValueError, "Hoja excede"):
            procesar_inventario(path, "Sintetica")

    def test_zip_and_file_limits_still_apply_to_accepted_blank_case(self):
        path = self.case("far_blank")
        for limits in ({"max_archivo_bytes": 1}, {"max_miembro_bytes": 1},
                       {"max_descomprimido_bytes": 1}, {"max_miembros": 1}, {"max_ratio": 1}):
            with self.subTest(limits=limits):
                self.inspect(path, accepted=False, limits=limits)

    def test_far_blank_cannot_bypass_row_limit(self):
        self.inspect(self.case("far_blank"), accepted=False, limits={"max_filas": 1})

    def test_analysis_budget_still_applies_with_far_empty_formatting(self):
        path = self.folder / "analysis.xlsx"
        book = Workbook()
        sheet = book.active
        for row in range(1, 21):
            sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
            sheet.cell(row, 1, "Label %d" % row)
        sheet["XFD2"].number_format = "0.00"
        book.save(path)
        book.close()
        with patch.object(workbook_inspector, "MAX_TRABAJO_ANALISIS", 100):
            with self.assertRaisesRegex(ValueError, "presupuesto"):
                inspeccionar_libro(path)

    def test_configured_limits_are_unchanged(self):
        self.assertEqual(LIMITES, {
            "max_archivo_bytes": 20 * 1024 * 1024,
            "max_descomprimido_bytes": 100 * 1024 * 1024,
            "max_miembro_bytes": 30 * 1024 * 1024,
            "max_ratio": 100, "max_miembros": 1000,
            "max_filas": 100000, "max_columnas": 256, "max_celdas": 1000000,
        })


if __name__ == "__main__":
    unittest.main()
