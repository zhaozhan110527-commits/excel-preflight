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

def test_alias_and_range_without_number_type():
    rows = [["Student ID","Score"],["1","105"]]
    rules = [{"header":"Student ID","req":True,"uniq":True},
             {"header":"Score","type":"text","min":0,"max":100}]
    r = check(rows, rules=rules)
    assert any("Above maximum" in e["issue"] for e in r["errors"])

def test_no_data_rows():
    r = check([["Name"]])
    assert r["errorCount"] >= 1

def test_extra_column_flagged():
    r = check([["Name"],["Alice","extra"]])
    assert any("Empty header" in e["issue"] for e in r["errors"])
    assert len(r["headers"]) == 2
