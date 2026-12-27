from __future__ import annotations

import sqlite3

import pytest

from scripts.backup_sqlite import make_backup, restore_check


def test_online_backup_is_complete_and_can_be_restored(tmp_path):
    source = tmp_path / "live.sqlite3"
    with sqlite3.connect(source) as connection:
        connection.execute("PRAGMA journal_mode=WAL")
        connection.execute("CREATE TABLE entries (id INTEGER PRIMARY KEY, amount TEXT NOT NULL)")
        connection.execute("INSERT INTO entries (amount) VALUES ('12.34')")

    destination = tmp_path / "backups"
    first = make_backup(source, destination, keep=1)
    restore_check(first)
    with sqlite3.connect(first) as connection:
        assert connection.execute("SELECT amount FROM entries").fetchall() == [("12.34",)]

    with sqlite3.connect(source) as connection:
        connection.execute("INSERT INTO entries (amount) VALUES ('56.78')")
    second = make_backup(source, destination, keep=1)
    assert second != first
    assert not first.exists()
    with sqlite3.connect(second) as connection:
        assert connection.execute("SELECT amount FROM entries ORDER BY id").fetchall() == [
            ("12.34",), ("56.78",)
        ]


def test_backup_refuses_missing_database(tmp_path):
    with pytest.raises(FileNotFoundError):
        make_backup(tmp_path / "missing.sqlite3", tmp_path / "backups")
    assert not (tmp_path / "backups").exists()
