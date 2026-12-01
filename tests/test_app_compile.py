"""Pastikan semua file aplikasi bisa dikompilasi (mencegah syntax error lolos)."""
import py_compile
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent


@pytest.mark.parametrize("nama", ["app.py", "main.py", "lampiran5.py", "lampiran6.py",
                                  "lampiran7.py", "buat_referensi_notes.py"])
def test_compile(nama):
    py_compile.compile(str(ROOT / nama), doraise=True)
