"""Run the Python and Apps Script integration suites with one command."""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


def main() -> int:
    commands = (
        [sys.executable, "-m", "pytest", "-q"],
        ["node", "--test", "tests/apps_script_integration.test.cjs"],
    )
    for command in commands:
        print("Eseguo:", " ".join(command), flush=True)
        try:
            result = subprocess.run(command, cwd=ROOT, check=False)
        except FileNotFoundError as error:
            print(f"Comando non disponibile: {error}", file=sys.stderr)
            return 1
        if result.returncode:
            return result.returncode
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
