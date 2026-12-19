from pathlib import Path
import tempfile
from openpyxl import Workbook, load_workbook
from engine import main, inspect_grid

SAMPLE = {"rows": [["=B1"], [0], ["=B3"]]}


def benchmark():
    with tempfile.TemporaryDirectory() as t:
        p = Path(t) / "input.xlsx"
        out = Path(t) / "review.xlsx"
        book = Workbook()
        for i in range(1, 10):
            book.active.append([i, f"=A{i}*2", f"=A{i}+$A$1"])
        for k, v in {"B2": 4, "B4": None, "B6": "=A6*3", "B8": "=#REF!"}.items():
            book.active[k] = v
        book.save(p)
        original = p.read_bytes()
        r = main([p, "--review", out])
        assert [x["cell"] for x in r["findings"]] == ["B2", "B4", "B6", "B8"]
        assert (
            load_workbook(out).active["D2"].data_type == "s"
            and p.read_bytes() == original
        )
        return r


def test_clean():
    assert not inspect_grid([["=B1"], ["=B2"], ["=B3"]])["findings"]


def test_disagreement():
    assert not inspect_grid([["=B1"], [8], ["=B3*2"]])["findings"]
