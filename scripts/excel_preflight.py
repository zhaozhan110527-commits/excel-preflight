#!/usr/bin/env python3
"""Excel/CSV import preflight checker. Stdlib only, files stay local."""
import argparse, csv, json, re, sys, zipfile
from decimal import Decimal, InvalidOperation
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}

def col_idx(ref):
    m = re.match(r"([A-Z]+)", ref or "")
    n = 0
    for ch in (m.group(1) if m else ""):
        n = n * 26 + ord(ch) - 64
    return n - 1

def col_name(i):
    s = ""; i += 1
    while i:
        i, m = divmod(i - 1, 26); s = chr(65 + m) + s
    return s

def read_xlsx(path, sheet=None):
    with zipfile.ZipFile(path) as z:
        infos = z.infolist()
        if len(infos) > 1000 or sum(i.file_size for i in infos) > 200_000_000:
            raise ValueError("XLSX 文件过大或成员过多，已拒绝解析")
        names = z.namelist()
        shared = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{NS['m']}}}t")))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        relmap = {r.get("Id"): r.get("Target") for r in rels}
        sheets = [(s.get("name"), relmap[s.get(f"{{{NS['r']}}}id")]) for s in wb.find("m:sheets", NS)]
        if sheet and sheet not in [n for n, _ in sheets]:
            raise ValueError(f"工作表不存在：{sheet}（有：{', '.join(n for n,_ in sheets)}）")
        target = next((t for n, t in sheets if n == sheet), sheets[0][1])
        target = target.lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        root = ET.fromstring(z.read(target))
        rows = []
        for row in root.iter(f"{{{NS['m']}}}row"):
            rnum = int(row.get("r") or (len(rows) + 1))
            while len(rows) < rnum - 1:
                rows.append([])
            cells = {}
            for c in row.findall("m:c", NS):
                i = col_idx(c.get("r")); t = c.get("t")
                v = c.find("m:v", NS); isv = c.find("m:is", NS)
                if t == "s" and v is not None:
                    val = shared[int(v.text)]
                elif isv is not None:
                    val = "".join(x.text or "" for x in isv.iter(f"{{{NS['m']}}}t"))
                elif v is not None:
                    val = v.text or ""
                else:
                    val = ""
                cells[i] = val
            rows.append([cells.get(i, "") for i in range(max(cells) + 1)] if cells else [])
        return rows

def read_file(path, sheet=None):
    if path.lower().endswith(".csv"):
        with open(path, newline="", encoding="utf-8-sig") as f:
            return list(csv.reader(f))
    return read_xlsx(path, sheet)

def guess_rule(header, samples):
    h = header.lower(); rule = {"header": header, "type": "text"}
    if re.search(r"学号|姓名|编号|^id$", h): rule["required"] = True
    if re.search(r"学号|编号|^id$", h): rule["unique"] = True
    if re.search(r"手机|电话|^phone$|^tel$|phone_|_phone", h): rule["type"] = "phone"
    elif re.search(r"邮箱|email|mail", h): rule["type"] = "email"
    elif re.search(r"身份证|idcard", h): rule["type"] = "idcard"
    elif re.search(r"日期|^date$|_date$|date_|时间", h): rule["type"] = "date"
    elif any(samples) and all(_is_num(s) for s in samples if s):
        rule["type"] = "number"
    if re.search(r"成绩|分数", h): rule.update(type="number", min=0, max=100)
    if re.search(r"年龄", h): rule.update(type="number", min=0, max=150)
    if "性别" in h: rule["enum"] = ["男", "女"]
    return rule

def _is_num(v):
    if not re.fullmatch(r"[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?", str(v).strip()):
        return False
    try: Decimal(str(v)); return True
    except InvalidOperation: return False

def type_ok(t, v):
    if t == "number": return _is_num(v)
    if t == "phone": return bool(re.fullmatch(r"1[3-9][0-9]{9}", v))
    if t == "email": return bool(re.fullmatch(r"[^\s@.]+(\.[^\s@.]+)*@[^\s@.]+(\.[^\s@.]+)+", v))
    if t == "date":
        if _is_num(v) and 20000 <= float(v) <= 80000:
            return True  # Excel 原生日期序列值
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S"):
            try: datetime.strptime(v, fmt); return True
            except ValueError: pass
        return False
    if t == "idcard":
        if not re.fullmatch(r"\d{17}[\dXx]", v): return False
        w = [7,9,10,5,8,4,2,1,6,3,7,9,10,5,8,4,2]
        return "10X98765432"[sum(int(v[i])*w[i] for i in range(17)) % 11] == v[17].upper()
    return True

TYPE_LABEL = {"number":"不是数字","date":"不是有效日期","phone":"不是有效手机号",
              "email":"不是有效邮箱","idcard":"不是有效身份证号"}

def check(rows, header_row=1, rules=None):
    if header_row < 1:
        raise ValueError("--header-row 必须 >= 1")
    if rules is not None:
        if not isinstance(rules, list):
            raise ValueError("规则 JSON 必须是数组")
        for r in rules:
            if not isinstance(r, dict) or "header" not in r:
                raise ValueError("每条规则必须是带 header 的对象")
            if r.get("type", "text") not in ("text","number","date","phone","email","idcard"):
                raise ValueError(f"未知规则类型：{r.get('type')}")
            for k in ("required", "unique"):
                if k in r and not isinstance(r[k], bool):
                    raise ValueError(f"规则 {k} 必须是 true/false")
            if r.get("min") not in (None, "") and r.get("max") not in (None, "") \
                    and Decimal(str(r["min"])) > Decimal(str(r["max"])):
                raise ValueError("规则 min 不能大于 max")
    rows = rows[header_row-1:]
    while rows and not any(str(c).strip() for c in rows[-1]): rows.pop()
    if not rows: raise ValueError("文件里没有数据")
    width = max(len(r) for r in rows)
    first = list(rows[0]) + [""] * (width - len(rows[0]))
    headers = [str(h).strip() or f"列{i+1}" for i, h in enumerate(first)]
    errors = []
    seen_h = {}
    for i, h in enumerate(first):
        t = str(h).strip()
        if not t: errors.append({"row":header_row,"col":col_name(i),"value":"","issue":"表头为空"})
        elif t in seen_h: errors.append({"row":header_row,"col":f"{col_name(i)} {t}","value":t,"issue":f"表头重复，首次在 {seen_h[t]} 列"})
        else: seen_h[t] = col_name(i)
    if rules is None:
        rules = [guess_rule(h, [str(r[i]) if i < len(r) else "" for r in rows[1:6]])
                 for i, h in enumerate(headers)]
    missing = [r["header"] for r in rules if r["header"] not in headers]
    if missing:
        raise ValueError("规则要求的列不存在：" + "、".join(missing))
    by_header = {r.get("header"): r for r in rules}
    rules = [by_header.get(h, {"header": h, "type": "text"}) for h in headers]
    seen = [dict() for _ in headers]
    data_rows = 0
    for ri, row in enumerate(rows[1:], start=1):
        if not any(str(c).strip() for c in row): continue
        data_rows += 1
        for c, h in enumerate(headers):
            raw = str(row[c]) if c < len(row) and row[c] is not None else ""
            v, rule = raw.strip(), rules[c]
            loc = {"row": ri + header_row, "col": f"{col_name(c)} {h}", "value": v}
            if raw != v and v: errors.append({**loc, "issue": "值前后有空格"})
            if not v:
                if rule.get("required"): errors.append({**loc, "issue": "必填为空"})
                continue
            t = rule.get("type", "text")
            if not type_ok(t, v): errors.append({**loc, "issue": TYPE_LABEL.get(t, "类型错误")})
            enum = rule.get("enum") or []
            if isinstance(enum, str): enum = [s.strip() for s in re.split(r"[,，]", enum) if s.strip()]
            if enum and v not in enum: errors.append({**loc, "issue": "不在枚举值内（允许：" + "/".join(enum) + "）"})
            if rule.get("unique"):
                if v in seen[c]: errors.append({**loc, "issue": f"重复值，首次出现在第 {seen[c][v]} 行"})
                else: seen[c][v] = ri + header_row
            if t == "number" and _is_num(v):
                if rule.get("min") not in (None, "") and Decimal(v) < Decimal(str(rule["min"])):
                    errors.append({**loc, "issue": f"小于最小值 {rule['min']}"})
                if rule.get("max") not in (None, "") and Decimal(v) > Decimal(str(rule["max"])):
                    errors.append({**loc, "issue": f"大于最大值 {rule['max']}"})
            if re.fullmatch(r"\d+\.?\d*[eE][+-]?\d+", v):
                errors.append({**loc, "issue": "疑似科学计数法，长数字可能已丢精度", "severity": "warning"})
            if re.fullmatch(r"\d{16,}", v):
                errors.append({**loc, "issue": "16位以上纯数字，Excel 可能已丢精度，建议设为文本", "severity": "warning"})
    err_n = sum(1 for e in errors if e.get("severity") != "warning")
    return {"headers": headers, "dataRows": data_rows, "errorCount": err_n,
            "warningCount": len(errors) - err_n, "errors": errors}

def main(argv=None):
    ap = argparse.ArgumentParser(description="Excel/CSV 导入前体检")
    ap.add_argument("file"); ap.add_argument("--rules", help="规则 JSON 文件")
    ap.add_argument("--header-row", type=int, default=1)
    ap.add_argument("--sheet", help="工作表名（默认第一个）")
    ap.add_argument("--out", help="报告输出路径（.csv 或 .json）")
    ap.add_argument("--force", action="store_true", help="允许覆盖已存在的报告文件")
    ap.add_argument("--show-values", action="store_true", help="报告中显示原始值（默认脱敏手机号/身份证）")
    a = ap.parse_args(argv)
    try:
        return run(a)
    except (OSError, ValueError, KeyError, zipfile.BadZipFile, json.JSONDecodeError) as e:
        print(f"错误：{e}", file=sys.stderr)
        return 2

def mask(v):
    v = str(v)
    if re.fullmatch(r"1[3-9][0-9]{9}", v): return v[:3] + "****" + v[-4:]
    if re.fullmatch(r"[0-9]{17}[0-9Xx]", v): return v[:4] + "**********" + v[-4:]
    return v

def csv_safe(v):
    v = str(v)
    return "'" + v if v[:1] in ("=", "+", "-", "@", "\t", "\r") else v

def run(a):
    if not a.file.lower().endswith((".xlsx", ".csv")):
        raise ValueError("只支持 .xlsx / .csv（老式 .xls 请另存为 .xlsx）")
    if a.out:
        if not a.out.lower().endswith((".csv", ".json")):
            raise ValueError("--out 只支持 .csv 或 .json")
        out_resolved = Path(a.out).resolve()
        for src in (a.file, a.rules):
            if src and out_resolved == Path(src).resolve():
                raise ValueError("--out 不能与源文件/规则文件相同，拒绝覆盖")
        if Path(a.out).exists() and not a.force:
            raise ValueError("报告文件已存在，加 --force 才覆盖")
    rules = json.loads(Path(a.rules).read_text(encoding="utf-8")) if a.rules else None
    result = check(read_file(a.file, a.sheet), a.header_row, rules)
    if not a.show_values:
        for e in result["errors"]:
            e["value"] = mask(e["value"])
    result = {"file": Path(a.file).name, **result}
    if a.out and a.out.lower().endswith(".csv"):
        with open(a.out, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f); w.writerow(["row","col","value","issue","severity"])
            for e in result["errors"]:
                w.writerow([e["row"], csv_safe(e["col"]), csv_safe(e["value"]),
                            csv_safe(e["issue"]), e.get("severity", "error")])
    elif a.out:
        Path(a.out).write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"数据行 {result['dataRows']}，错误 {result['errorCount']}，警告 {result['warningCount']}")
    for e in result["errors"]:
        tag = "警告" if e.get("severity") == "warning" else "错误"
        print(f"[{tag}] 第{e['row']}行 {e['col']} 值={e['value']!r} {e['issue']}")
    return 1 if result["errorCount"] else 0

if __name__ == "__main__":
    sys.exit(main())
