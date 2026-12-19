import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent.parent / "scripts"))
from excel_preflight import check

def test_demo_errors():
    rows = [["Student ID","Score"],["1","90"],["1","120"],["","abc"]]
    r = check(rows)
    issues = [e["issue"] for e in r["errors"]]
    assert any("Duplicate" in i for i in issues)
    assert any("Above maximum" in i for i in issues)
    assert any("Required" in i for i in issues)
    assert any("Not a number" in i for i in issues)

def test_clean():
    assert check([["Name","Score"],["Alice","88"]])["errorCount"] == 0
