import importlib.util
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

REPO_ROOT = Path(__file__).resolve().parents[1]
SCRIPT_PATH = REPO_ROOT / "converter-planilha-para-import.py"


def _load_api_convert():
    spec = importlib.util.spec_from_file_location("convert", REPO_ROOT / "api" / "convert.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def _make_preformatted_sheet(path: Path) -> None:
    """Format C: already in output layout, headers on row 1, data from row 2,
    extra columns (净重/毛重/尺寸) and already-English colors."""
    wb = Workbook()
    ws = wb.active
    ws.append(["型号", "箱号", "车架号", "电机号", "颜色", "净重", "毛重", "尺寸"])
    ws.append(["HE-15", "4403", "R2WSE3000TA004853", "SF60V35H1000W2604013667", "Metallic Gray", "72KG", "82KG", "138*37*65"])
    ws.append(["HE-15", "4404", "R2WSE3000TA004854", "SF60V35H1000W2604013665", "SILVER GRAY", "72KG", "82KG", "138*37*65"])
    ws.append(["HE-15", "4405", "R2WSE3000TA004855", "SF60V35H1000W2604013555", "Wine Red", "72KG", "82KG", "138*37*65"])
    wb.save(path)


class ConverterCliTest(unittest.TestCase):
    def test_cli_converts_basic_sheet(self) -> None:
        with tempfile.TemporaryDirectory() as tmp_dir:
            input_path = Path(tmp_dir) / "entrada.xlsx"
            output_path = Path(tmp_dir) / "saida.xlsx"

            wb = Workbook()
            ws = wb.active
            ws.title = "Packing List"
            ws.append(["Shipment title"])
            ws.append(["车架号", "电机号", "电池号", "生产日期", "颜色", "箱号", "备注"])
            ws.append(["JE-7EV25-11-0767", "LM60V1000W2601090076", "", "", "红色", "540", "ok"])
            wb.save(input_path)

            result = subprocess.run(
                [sys.executable, str(SCRIPT_PATH), str(input_path), "--output", str(output_path)],
                cwd=REPO_ROOT,
                capture_output=True,
                text=True,
                check=False,
            )

            self.assertEqual(result.returncode, 0, msg=result.stderr or result.stdout)
            self.assertTrue(output_path.exists(), msg=result.stdout)

            out_wb = load_workbook(output_path, data_only=True)
            ws_out = out_wb.active

            self.assertEqual(ws_out.cell(1, 1).value, "型号")
            self.assertEqual(ws_out.cell(2, 1).value, "JE-7")
            self.assertEqual(ws_out.cell(2, 2).value, "540#")
            self.assertEqual(ws_out.cell(2, 3).value, "JE-7EV25-11-0767")
            self.assertEqual(ws_out.cell(2, 5).value, "Red")


    def test_cli_converts_preformatted_sheet(self) -> None:
        with tempfile.TemporaryDirectory() as tmp_dir:
            input_path = Path(tmp_dir) / "entrada.xlsx"
            output_path = Path(tmp_dir) / "saida.xlsx"
            _make_preformatted_sheet(input_path)

            result = subprocess.run(
                [sys.executable, str(SCRIPT_PATH), str(input_path), "--output", str(output_path)],
                cwd=REPO_ROOT, capture_output=True, text=True, check=False,
            )
            self.assertEqual(result.returncode, 0, msg=result.stderr or result.stdout)

            ws_out = load_workbook(output_path, data_only=True).active
            self.assertEqual(ws_out.cell(2, 1).value, "HE-15")
            self.assertEqual(ws_out.cell(2, 2).value, "4403#")
            self.assertEqual(ws_out.cell(2, 3).value, "R2WSE3000TA004853")
            self.assertEqual(ws_out.cell(2, 5).value, "Metallic")   # normalizado
            self.assertEqual(ws_out.cell(3, 5).value, "Silver")     # SILVER GRAY → Silver
            self.assertEqual(ws_out.cell(4, 5).value, "Red")        # Wine Red → Red


class ApiPreformattedTest(unittest.TestCase):
    def test_api_parses_preformatted_format_c(self) -> None:
        convert = _load_api_convert()
        with tempfile.TemporaryDirectory() as tmp_dir:
            input_path = Path(tmp_dir) / "entrada.xlsx"
            _make_preformatted_sheet(input_path)
            result = convert.process_file(input_path.read_bytes())

        stats = result["stats"]
        self.assertEqual(stats["total"], 3)
        self.assertIn("HE-15", stats["models"])
        self.assertEqual(stats["models"]["HE-15"]["count"], 3)
        self.assertEqual(stats["warnings"], [])  # cores normalizadas → sem avisos
        colors = stats["models"]["HE-15"]["colors"]
        self.assertEqual(colors, {"Metallic": 1, "Silver": 1, "Red": 1})


if __name__ == "__main__":
    unittest.main()
