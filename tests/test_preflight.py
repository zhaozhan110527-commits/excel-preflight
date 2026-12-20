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

def test_strict_date_and_number():
    rows = [["Date","Amount"],["2025-02-29","Infinity"],["2025-02-28","0x10"]]
    rules = [{"header":"Date","type":"date"},{"header":"Amount","type":"number"}]
    r = check(rows, rules=rules)
    assert r["errorCount"] == 3, r["errors"]

def test_missing_rule_column_raises():
    try:
        check([["Name"],["Alice"]], rules=[{"header":"Nope"}])
        assert False
    except ValueError:
        pass

def test_mask_and_csv_safe():
    import sys, pathlib
    sys.path.insert(0, str(pathlib.Path(__file__).parent.parent / "scripts"))
    from excel_preflight import mask, csv_safe
    assert mask("13800138000") == "138****8000"
    assert csv_safe("=SUM(A1)") == "'=SUM(A1)"

def test_duplicate_rule_rejected():
    try:
        check([["Score"],["105"]], rules=[{"header":"Score","max":100},{"header":"Score"}])
        assert False
    except ValueError:
        pass

def test_nonfinite_range_rejected():
    try:
        check([["Score"],["5"]], rules=[{"header":"Score","min":"NaN"}])
        assert False
    except ValueError:
        pass

def test_duplicate_header_is_data_error_not_config():
    r = check([["Name","Name"],["Alice","Bob"]])
    assert r["errorCount"] >= 1

def test_header_null_rejected():
    try:
        check([["Name"],["Alice"]], rules=[{"header": None}])
        assert False
    except ValueError:
        pass

def test_mobile_guess():
    r = check([["Mobile"],["123"]])
    assert any("mobile" in e["issue"] for e in r["errors"])

def test_unknown_rule_field_rejected():
    try:
        check([["Code"],["A"],["A"]], rules=[{"header":"Code","uniqe":True}])
        assert False
    except ValueError:
        pass
