import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).parent.parent / "scripts"))
from excel_preflight import check

def test_demo_errors():
    rows = [["学号","成绩"],["1","90"],["1","120"],["","abc"]]
    r = check(rows)
    issues = [e["issue"] for e in r["errors"]]
    assert any("重复" in i for i in issues)
    assert any("大于最大值" in i for i in issues)
    assert any("必填" in i for i in issues)
    assert any("不是数字" in i for i in issues)

def test_clean():
    assert check([["姓名","成绩"],["张三","88"]])["errorCount"] == 0
