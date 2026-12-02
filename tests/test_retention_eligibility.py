"""Regresión del matching de Retención y de grupos completos."""

from datetime import datetime
from pathlib import Path
import sys
import tempfile
import unittest

from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from bps_compensador.batch import merge_proposal_groups, pending_files
from bps_compensador.modes.retencion import process


class RetentionEligibilityTests(unittest.TestCase):
    def test_pending_files_include_uppercase_xlsx(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            (root / "VIP.XLSX").touch()
            (root / "GPC.xlsx").touch()
            (root / "~$temporal.xlsx").touch()
            self.assertEqual({path.name for path in pending_files(root)},
                             {"VIP.XLSX", "GPC.xlsx"})

    def test_rows_without_base_or_indicator_can_still_match(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            auxiliary = Workbook()
            auxiliary.active.append(["Indicativo", "Porcentaje"])
            auxiliary.active.append(["G", 15])
            auxiliary.save(root / "retenciones.xlsx")
            auxiliary.close()

            source = Workbook()
            sheet = source.active
            sheet.append(["Sociedad", "Acreedor", "Asignación", "Nº documento",
                          "Clase de documento", "Fe.contabilización",
                          "Importe en moneda doc.", "Importe base de retención",
                          "Indicador retención"])
            day = datetime(2026, 11, 20)
            cases = [
                ("A", "1", 100, 100, "G"), ("A", "2", -100, -100, "G"),
                ("B", "3", 50, 0, None), ("B", "4", -50, 0, None),
                ("C", "5", 75, 100, "G"), ("C", "6", -60, 0, "G"),
                ("D", "7", 40, 10, "Z"), ("D", "8", -40, -10, "Z"),
            ]
            for account, document, amount, base, indicator in cases:
                sheet.append(["1000", account, None, document, "KR", day,
                              amount, base, indicator])
            source.save(root / "entrada.xlsx")
            source.close()

            stats = process(root / "entrada.xlsx", root / "retenciones.xlsx",
                            root / "resultado.xlsx")
            self.assertEqual(stats["groups"], 4)
            self.assertEqual(stats["proposed_rows"], 8)

            result = load_workbook(root / "resultado.xlsx", read_only=True, data_only=True)
            values = list(result.active.iter_rows(values_only=True))
            headers = {name: index for index, name in enumerate(values[0])}
            matches = {row[headers["Nº documento"]]: row[headers["TIPO_MATCH"]]
                       for row in values[1:]}
            self.assertEqual(matches["1"], "R02_1A1_RETENCION")
            self.assertEqual(matches["2"], "R02_1A1_RETENCION")
            self.assertEqual(matches["3"], "R02_1A1_EXACTO")
            self.assertEqual(matches["4"], "R02_1A1_EXACTO")
            self.assertEqual(matches["5"], "R02_1A1_RETENCION")
            self.assertEqual(matches["6"], "R02_1A1_RETENCION")
            # Un indicativo no parametrizado no ajusta el importe.
            self.assertEqual(matches["7"], "R02_1A1_EXACTO")
            self.assertEqual(matches["8"], "R02_1A1_EXACTO")
            result.close()

    def test_consolidation_skips_a_group_if_one_member_is_already_used(self):
        first = Workbook()
        first.active.append(["PROPUESTA_COMPENSACION", "TIPO_MATCH"])
        for code in ("FIRST", "FIRST", None, None, None):
            first.active.append([code, "MM01_1A1_EXACTO" if code else None])
        later = Workbook()
        later.active.append(["PROPUESTA_COMPENSACION", "TIPO_MATCH"])
        for code in (None, "SPLIT", "SPLIT", "WHOLE", "WHOLE"):
            later.active.append([code, "R02_1A1_EXACTO" if code else None])

        proposals = {}
        self.assertEqual(merge_proposal_groups(proposals, first.active), 1)
        self.assertEqual(merge_proposal_groups(proposals, later.active), 1)
        self.assertEqual(set(proposals), {2, 3, 5, 6})
        self.assertEqual(proposals[3]["PROPUESTA_COMPENSACION"], "FIRST")
        self.assertEqual(proposals[5]["PROPUESTA_COMPENSACION"], "WHOLE")
        first.close()
        later.close()


if __name__ == "__main__":
    unittest.main()
