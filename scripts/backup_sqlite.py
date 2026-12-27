"""Online SQLite backups for the local Palace installation.

Run once or keep running beside the app. Each backup uses SQLite's backup API,
passes an integrity check, and is restored into a temporary database as a drill.
"""

from __future__ import annotations

import argparse
import os
import sqlite3
import tempfile
import time
from datetime import datetime, timezone
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
DEFAULT_SOURCE = Path(os.environ.get("PALACE_DB_PATH", ROOT / "backend" / "palace.sqlite3"))
DEFAULT_DESTINATION = Path(os.environ.get("PALACE_BACKUP_DIR", Path.home() / ".palace" / "backups"))


def _check_integrity(connection: sqlite3.Connection) -> None:
    result = connection.execute("PRAGMA integrity_check").fetchone()
    if result != ("ok",):
        raise RuntimeError(f"Controllo integrità SQLite fallito: {result}")


def restore_check(backup: Path) -> None:
    """Restore a backup to a temporary file and verify the restored copy."""
    backup = backup.expanduser().resolve()
    if not backup.is_file():
        raise FileNotFoundError(backup)
    with tempfile.TemporaryDirectory(prefix="palace-restore-check-") as temporary:
        restored = Path(temporary) / "restored.sqlite3"
        with sqlite3.connect(backup.as_uri() + "?mode=ro", uri=True) as source:
            _check_integrity(source)
            with sqlite3.connect(restored) as target:
                source.backup(target)
                _check_integrity(target)


def make_backup(source: Path, destination: Path, keep: int = 30) -> Path:
    source = source.expanduser().resolve()
    destination = destination.expanduser().resolve()
    if not source.is_file():
        raise FileNotFoundError(source)
    if keep < 1:
        raise ValueError("Il numero di backup da conservare deve essere almeno 1")
    destination.mkdir(parents=True, exist_ok=True, mode=0o700)
    timestamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%S%fZ")
    final = destination / f"palace-{timestamp}.sqlite3"
    temporary = destination / f".{final.name}.partial"
    try:
        with sqlite3.connect(source.as_uri() + "?mode=ro", uri=True, timeout=30) as live:
            with sqlite3.connect(temporary) as copy:
                live.backup(copy)
                _check_integrity(copy)
        temporary.chmod(0o600)
        restore_check(temporary)
        temporary.replace(final)
    finally:
        temporary.unlink(missing_ok=True)
    for old in sorted(destination.glob("palace-*.sqlite3"), reverse=True)[keep:]:
        old.unlink()
    return final


def main() -> int:
    parser = argparse.ArgumentParser(description="Backup e verifica SQLite Palace")
    parser.add_argument("--source", type=Path, default=DEFAULT_SOURCE)
    parser.add_argument("--destination", type=Path, default=DEFAULT_DESTINATION)
    parser.add_argument("--keep", type=int, default=30)
    parser.add_argument("--interval", type=int, default=3600, help="Secondi tra backup in --watch")
    parser.add_argument("--watch", action="store_true", help="Ripeti il backup finché l'app è avviata")
    parser.add_argument("--restore-check", type=Path, help="Verifica una copia ripristinandola in una cartella temporanea")
    args = parser.parse_args()
    if args.restore_check:
        restore_check(args.restore_check.resolve())
        print(f"Ripristino di prova riuscito: {args.restore_check}", flush=True)
        return 0
    if args.interval < 60:
        parser.error("--interval deve essere almeno 60 secondi")
    while True:
        try:
            backup = make_backup(args.source.resolve(), args.destination.expanduser().resolve(), args.keep)
            print(f"Backup verificato: {backup}", flush=True)
        except (OSError, sqlite3.Error, RuntimeError, ValueError) as error:
            print(f"Backup non riuscito: {error}", flush=True)
            if not args.watch:
                return 1
        if not args.watch:
            return 0
        time.sleep(args.interval)


if __name__ == "__main__":
    raise SystemExit(main())
