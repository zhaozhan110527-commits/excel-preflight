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
            raise ValueError("XLSX file too large or too many members; refused")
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
            raise ValueError(f"Sheet not found: {sheet} (available: {', '.join(n for n,_ in sheets)})")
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
    if re.search(r"学号|姓名|编号|^id$|student.?id|full.?name|^name$|order.?id|sku", h): rule["required"] = True
    if re.search(r"学号|编号|^id$|student.?id|order.?id|sku", h): rule["unique"] = True
    if re.search(r"手机|电话|^phone$|^tel$|phone_|_phone|^mobile$|^mobile_|_mobile$|_mobile_|^mobile[\s_-]?number$|^mobilephone$|^tel$|phone_|_phone", h): rule["type"] = "phone"
    elif re.search(r"邮箱|email|mail", h): rule["type"] = "email"
    elif re.search(r"身份证|idcard", h): rule["type"] = "idcard"
    elif re.search(r"日期|^date$|_date$|date_|时间", h): rule["type"] = "date"
    elif any(samples) and all(_is_num(s) for s in samples if s):
        rule["type"] = "number"
    if re.search(r"成绩|分数|score|grade", h): rule.update(type="number", min=0, max=100)
    if re.search(r"年龄|^age$", h): rule.update(type="number", min=0, max=150)
    if "性别" in h: rule["enum"] = ["男", "女"]
    if re.search(r"^gender$|^sex$", h): rule["enum"] = ["Male", "Female"]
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
            return True  # Excel 原生日期序Column 值
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S"):
            try: datetime.strptime(v, fmt); return True
            except ValueError: pass
        return False
    if t == "idcard":
        if not re.fullmatch(r"\d{17}[\dXx]", v): return False
        w = [7,9,10,5,8,4,2,1,6,3,7,9,10,5,8,4,2]
        return "10X98765432"[sum(int(v[i])*w[i] for i in range(17)) % 11] == v[17].upper()
    return True

TYPE_LABEL = {"number":"Not a number","date":"Not a valid date","phone":"Not a valid mobile number",
              "email":"Not a valid email","idcard":"Not a valid ID card number"}

def check(rows, header_row=1, rules=None):
    if header_row < 1:
        raise ValueError("--header-row must be >= 1")
    if rules is not None:
        if not isinstance(rules, list):
            raise ValueError("Rules JSON must be an array")
        for r in rules:
            if not isinstance(r, dict) or "header" not in r:
                raise ValueError("Each rule must be an object with a header")
            if r.get("type", "text") not in ("text","number","date","phone","email","idcard"):
                raise ValueError(f"Unknown rule type: {r.get('type')}")
            unknown = set(r) - {"header","required","unique","req","uniq","type","min","max","enum"}
            if unknown:
                raise ValueError("Unknown rule fields: " + ", ".join(sorted(unknown)))
            if not isinstance(r.get("header"), str) or not r["header"].strip():
                raise ValueError("Rule header must be a non-empty string")
            for k in ("required", "unique", "req", "uniq"):
                if k in r and not isinstance(r[k], bool):
                    raise ValueError(f"Rule {k} must be true/false")
            for a, b in (("required", "req"), ("unique", "uniq")):
                if a in r and b in r and bool(r[a]) != bool(r[b]):
                    raise ValueError(f"Conflicting rule fields {a}/{b}")
                if a not in r and b in r: r[a] = r[b]
            for k in ("required", "unique"):
                if k in r and not isinstance(r[k], bool):
                    raise ValueError(f"Rule {k} must be true/false")
            for k in ("min", "max"):
                if k in r and r[k] is None:
                    raise ValueError(f"Rule {k} must be a number, not null")
                if r.get(k) not in (None, ""):
                    try:
                        d = Decimal(str(r[k]))
                    except Exception: raise ValueError(f"Rule {k} must be a number")
                    if not d.is_finite(): raise ValueError(f"Rule {k} must be finite")
            if "enum" in r and r["enum"] is not None:
                en = r["enum"]
                if isinstance(en, str): pass
                elif isinstance(en, list) and all(isinstance(x, str) for x in en): pass
                else: raise ValueError("Rule enum must be a string or list of strings")
            if r.get("min") not in (None, "") and r.get("max") not in (None, "") \
                    and Decimal(str(r["min"])) > Decimal(str(r["max"])):
                raise ValueError("Rule min must not exceed max")
    rows = rows[header_row-1:]
    while rows and not any(str(c).strip() for c in rows[-1]): rows.pop()
    if not rows: raise ValueError("No data in file")
    width = max(len(r) for r in rows)
    first = list(rows[0]) + [""] * (width - len(rows[0]))
    headers = [str(h).strip() or f"Column {i+1}" for i, h in enumerate(first)]
    errors = []
    seen_h = {}
    for i, h in enumerate(first):
        t = str(h).strip()
        if not t: errors.append({"row":header_row,"col":col_name(i),"value":"","issue":"Empty header"})
        elif t in seen_h: errors.append({"row":header_row,"col":f"{col_name(i)} {t}","value":t,"issue":f"Duplicate header, first at {seen_h[t]} column"})
        else: seen_h[t] = col_name(i)
    explicit_rules = rules is not None
    if rules is None:
        rules = [guess_rule(h, [str(r[i]) if i < len(r) else "" for r in rows[1:6]])
                 for i, h in enumerate(headers)]
    seen_rule = set()
    for r in (rules if explicit_rules else []):
        if r["header"] in seen_rule:
            raise ValueError("Duplicate rule for column: " + str(r["header"]))
        seen_rule.add(r["header"])
    missing = [r["header"] for r in rules if r["header"] not in headers]
    if missing:
        raise ValueError("Rule columns not found: " + " , ".join(missing))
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
            if raw != v and v: errors.append({**loc, "issue": "Leading/trailing spaces in value"})
            if not v:
                if rule.get("required"): errors.append({**loc, "issue": "Required value is empty"})
                continue
            t = rule.get("type", "text")
            if not type_ok(t, v): errors.append({**loc, "issue": TYPE_LABEL.get(t, "Invalid type")})
            enum = rule.get("enum") or []
            if isinstance(enum, str): enum = [s.strip() for s in re.split(r"[,，]", enum) if s.strip()]
            if enum and v not in enum: errors.append({**loc, "issue": "Not in allowed values (" + "/".join(enum) + ")"})
            if rule.get("unique"):
                if v in seen[c]: errors.append({**loc, "issue": f"Duplicate value, first seen on row {seen[c][v]}"})
                else: seen[c][v] = ri + header_row
            if (rule.get("min") not in (None, "") or rule.get("max") not in (None, "")) and not _is_num(v) and t != "number":
                errors.append({**loc, "issue": "Not a number"})
            if _is_num(v):
                if rule.get("min") not in (None, "") and Decimal(v) < Decimal(str(rule["min"])):
                    errors.append({**loc, "issue": f"Below minimum {rule['min']}"})
                if rule.get("max") not in (None, "") and Decimal(v) > Decimal(str(rule["max"])):
                    errors.append({**loc, "issue": f"Above maximum {rule['max']}"})
            if re.fullmatch(r"\d+\.?\d*[eE][+-]?\d+", v):
                errors.append({**loc, "issue": "Looks like scientific notation; long number may have lost precision", "severity": "warning"})
            if re.fullmatch(r"\d{16,}", v):
                errors.append({**loc, "issue": "16+ digit number; Excel may have truncated it, store as text", "severity": "warning"})
    if data_rows == 0:
        errors.append({"row": header_row, "col": col_name(0), "value": "", "issue": "No data rows"})
    err_n = sum(1 for e in errors if e.get("severity") != "warning")
    return {"headers": headers, "dataRows": data_rows, "errorCount": err_n,
            "warningCount": len(errors) - err_n, "errors": errors}

def main(argv=None):
    ap = argparse.ArgumentParser(description="Excel/CSV import preflight checker")
    ap.add_argument("file"); ap.add_argument("--rules", help="Rules JSON file")
    ap.add_argument("--header-row", type=int, default=1)
    ap.add_argument("--sheet", help="Sheet name (default: first)")
    ap.add_argument("--out", help="Report output path (.csv or .json)")
    ap.add_argument("--force", action="store_true", help="Allow overwriting an existing report file")
    ap.add_argument("--show-values", action="store_true", help="Show raw values (phone/ID masked by default)")
    a = ap.parse_args(argv)
    try:
        return run(a)
    except (OSError, ValueError, KeyError, zipfile.BadZipFile, json.JSONDecodeError) as e:
        print(f"Error: {e}", file=sys.stderr)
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
        raise ValueError("Only .xlsx / .csv supported (save legacy .xls as .xlsx)")
    if a.out:
        if not a.out.lower().endswith((".csv", ".json")):
            raise ValueError("--out must end with .csv or .json")
        out_resolved = Path(a.out).resolve()
        for src in (a.file, a.rules):
            if src and out_resolved == Path(src).resolve():
                raise ValueError("--out must differ from the source/rules file; refusing to overwrite")
        if Path(a.out).exists() and not a.force:
            raise ValueError("Report file exists; use --force to overwrite")
    rules = json.loads(Path(a.rules).read_text(encoding="utf-8")) if a.rules else None
    if a.rules and not isinstance(rules, list):
        raise ValueError("Rules JSON must be an array")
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
    print("Data rows {}, errors {}, warnings {}".format(result["dataRows"], result["errorCount"], result["warningCount"]))
    for e in result["errors"]:
        tag = "warnings" if e.get("severity") == "warning" else "errors"
        print(f"[{tag}] row {e['row']} {e['col']} value={e['value']!r} {e['issue']}")
    return 1 if result["errorCount"] else 0

if __name__ == "__main__":
    sys.exit(main())
