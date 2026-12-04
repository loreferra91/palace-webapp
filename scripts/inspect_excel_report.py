from __future__ import annotations

import json
import re
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.worksheet.formula import ArrayFormula


CELL_REF = re.compile(r"(?:'([^']+)'|([A-Za-zÀ-ÿ0-9 _.$-]+))!\$?([A-Z]{1,3})\$?(\d+)")


def formula_value(value: object) -> object:
    if isinstance(value, ArrayFormula):
        return {"type": "array", "ref": value.ref, "text": value.text}
    return value


def main() -> None:
    source = Path(sys.argv[1])
    formulas = load_workbook(source, data_only=False, read_only=False)
    cached = load_workbook(source, data_only=True, read_only=False)
    if len(sys.argv) > 2:
        for target in sys.argv[2:]:
            sheet_name, cell_range = target.split("!", 1)
            for row in formulas[sheet_name][cell_range]:
                for cell in row:
                    if cell.value is None and cached[sheet_name][cell.coordinate].value is None:
                        continue
                    print(
                        json.dumps(
                            {
                                "sheet": sheet_name,
                                "cell": cell.coordinate,
                                "value": formula_value(cell.value),
                                "cached": cached[sheet_name][cell.coordinate].value,
                                "number_format": cell.number_format,
                            },
                            ensure_ascii=False,
                            default=str,
                        )
                    )
        return
    print(json.dumps({"sheets": formulas.sheetnames}, ensure_ascii=False))
    for sheet_name in ("REPORT", "APPOGGIO"):
        sheet = formulas[sheet_name]
        print(json.dumps({"sheet": sheet_name, "max_row": sheet.max_row, "max_column": sheet.max_column}))

    report = formulas["REPORT"]
    report_cached = cached["REPORT"]
    references: set[tuple[str, str]] = set()
    for row in report.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            value = cell.value
            if isinstance(value, str) and value.startswith("="):
                for match in CELL_REF.finditer(value):
                    sheet_name = (match.group(1) or match.group(2) or "").strip()
                    references.add((sheet_name, f"{match.group(3)}{match.group(4)}"))
            print(
                json.dumps(
                    {
                        "sheet": "REPORT",
                        "cell": cell.coordinate,
                        "value": formula_value(value),
                        "cached": report_cached[cell.coordinate].value,
                        "number_format": cell.number_format,
                    },
                    ensure_ascii=False,
                    default=str,
                )
            )

    for sheet_name, coordinate in sorted(references):
        if sheet_name not in formulas.sheetnames:
            continue
        cell = formulas[sheet_name][coordinate]
        print(
            json.dumps(
                {
                    "dependency": True,
                    "sheet": sheet_name,
                    "cell": coordinate,
                    "value": formula_value(cell.value),
                    "cached": cached[sheet_name][coordinate].value,
                    "number_format": cell.number_format,
                },
                ensure_ascii=False,
                default=str,
            )
        )


if __name__ == "__main__":
    main()
