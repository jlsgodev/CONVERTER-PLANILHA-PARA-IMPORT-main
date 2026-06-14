import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

REPO_ROOT = Path(__file__).resolve().parents[1]
SCRIPT_PATH = REPO_ROOT / "converter-planilha-para-import.py"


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


if __name__ == "__main__":
    unittest.main()
