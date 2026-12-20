// Dependency-free web regression tests: runs the page script in Node's vm
// against a minimal DOM stub. Run: node tests/web_regressions.mjs
import fs from "node:fs";
import vm from "node:vm";
import assert from "node:assert";

const html = fs.readFileSync(new URL("../index.html", import.meta.url), "utf8");
const webHtml = fs.readFileSync(new URL("../web.html", import.meta.url), "utf8");
assert.strictEqual(html, webHtml, "index.html and web.html must stay identical");
const script = html.match(/<script>([\s\S]*)<\/script>/)[1];

class El {
  constructor(tag = "div") {
    this.tagName = tag.toUpperCase();
    this.children = [];
    this.style = {};
    this.dataset = {};
    this._value = "";
    Object.defineProperty(this, "value", {
      get() { return this._value; },
      set(v) { this._value = String(v); }, // DOM coerces value to string
    });
    this.textContent = "";
    this.hidden = false;
    this.disabled = false;
    this.files = [];
    this._html = "";
    this._byClass = {};
    this._tbody = null;
  }
  set innerHTML(v) {
    this._html = String(v);
    if (v === "") { this.children = []; return; }
    // sheet <option> list: value defaults to first option
    const opt = this._html.match(/<option>([^<]*)<\/option>/);
    if (opt && this.tagName === "SELECT") this.value = opt[1];
    // rule-row inputs created via innerHTML in setup()
    for (const m of this._html.matchAll(/<(input|select)[^>]*class="(\w+)"([^>]*)>/g)) {
      const el = new El(m[1]);
      el.className = m[2];
      if (/\bchecked\b/.test(m[3])) el.checked = true;
      const val = m[3].match(/value="([^"]*)"/);
      if (val) el.value = val[1];
      this._byClass[m[2]] = el;
    }
    const sel = this._html.match(/<select class="type">([\s\S]*?)<\/select>/);
    if (sel && this._byClass.type) {
      const chosen = sel[1].match(/<option value="(\w+)" selected/);
      this._byClass.type.value = chosen ? chosen[1] : "text";
    }
  }
  get innerHTML() { return this._html; }
  appendChild(c) { this.children.push(c); return c; }
  querySelector(sel) {
    if (sel === "tbody") {
      if (!this._tbody) this._tbody = new El("tbody");
      return this._tbody;
    }
    if (sel.startsWith(".")) return this._byClass[sel.slice(1)] || null;
    return null;
  }
  querySelectorAll(sel) {
    if (sel === "tbody tr" || sel === "tbody tr[data-row]")
      return this.querySelector("tbody").children;
    if (sel === "tr") return [];
    return [];
  }
  closest() { return null; }
  click() { if (this.onclick) this.onclick(); }
}

function loadPage(xlsxStub) {
  const byId = {};
  const industry = ["edu", "shop", "crm"].map((t) => {
    const b = new El("button"); b.dataset.tpl = t; return b;
  });
  const alerts = [];
  const store = {};
  const sandbox = {
    console,
    alert: (m) => alerts.push(String(m)),
    localStorage: {
      getItem: (k) => store[k] ?? null,
      setItem: (k, v) => { store[k] = v; },
    },
    document: {
      getElementById: (id) => (byId[id] ??= new El(id === "sheet" ? "select" : "div")),
      createElement: (tag) => new El(tag),
      querySelectorAll: (sel) => (sel === ".industryTpl" ? industry : []),
      addEventListener: () => {},
    },
    URL: { createObjectURL: () => "blob:x", revokeObjectURL: () => {} },
    Blob,
    setTimeout,
  };
  sandbox.window = sandbox;
  if (xlsxStub) sandbox.XLSX = xlsxStub;
  const ctx = vm.createContext(sandbox);
  vm.runInContext(script, ctx);
  const run = (code) => vm.runInContext(code, ctx);
  run('$("headerRow").value="1"');
  return { ctx, run, byId, alerts, industry };
}

const tick = () => new Promise((r) => setTimeout(r, 0));

// 1) Blank / whitespace internal header rows are rejected, state preserved.
{
  const { run, byId, alerts } = loadPage();
  run(`rawRows=[["Code","Name"],["1","Alice"],[],["  ",""],["2","Bob"]];rows=rawRows;setup();`);
  run(`$("check").onclick()`);
  const errorsBefore = run("lastErrors.length");
  for (const bad of ["3", "4"]) {
    byId.headerRow.value = bad;
    byId.applyHeader.onclick();
    assert.strictEqual(run("appliedHeaderRow"), 1, `blank row ${bad} must not apply`);
    assert.deepStrictEqual([...run("headers")], ["Code", "Name"]);
    assert.strictEqual(run("lastErrors.length"), errorsBefore);
    assert.match(alerts.at(-1), /blank/);
  }
  byId.headerRow.value = "5";
  byId.applyHeader.onclick();
  assert.strictEqual(run("appliedHeaderRow"), 5, "valid later header still applies");
}

// 2) XLSX used-range starting at row 3: rows below the start are rejected,
//    never silently corrected back to row 3.
{
  const xlsx = {
    read: () => ({ SheetNames: ["S"], Sheets: { S: { "!ref": "A3:B5" } } }),
    utils: {
      decode_range: () => ({ s: { r: 2, c: 0 } }),
      sheet_to_json: () => [["Code", "Name"], ["1", "Alice"], ["2", "Bob"]],
    },
  };
  const { run, byId, alerts } = loadPage(xlsx);
  await run(`loadFile({name:"a.xlsx",arrayBuffer:async()=>new ArrayBuffer(0)})`);
  assert.strictEqual(run("appliedHeaderRow"), 3);
  byId.headerRow.value = "4"; byId.applyHeader.onclick();
  assert.strictEqual(run("appliedHeaderRow"), 4);
  for (const bad of ["1", "2", "6", "9007199254740993"]) {
    byId.headerRow.value = bad; byId.applyHeader.onclick();
    assert.strictEqual(run("appliedHeaderRow"), 4, `row ${bad} rejected, state kept`);
  }
  assert.match(alerts.at(-1), /outside|beyond/);
  byId.headerRow.value = "3"; byId.applyHeader.onclick();
  assert.strictEqual(run("appliedHeaderRow"), 3);
}

// 3) Target-template upload: 11 pending-header inputs all rejected;
//    async read finishing after a header change is discarded.
{
  const { run, byId } = loadPage();
  run(`rawRows=[["Code","Name","Extra"],["1","Alice","x"]];rows=rawRows;setup();`);
  const upload = (text) =>
    byId.targetTpl.onchange({ target: { files: [{ name: "t.csv", text: async () => text }], value: "x" } });
  byId.headerRow.value = "1";
  await upload("Code,Name,Extra\n");
  assert.deepStrictEqual([...run("lastTargetHead")], ["Code", "Name", "Extra"]);
  for (const bad of ["2abc", "2.5", "0", "", "abc", "1.5", "1abc", "-1", "01", "2", "99"]) {
    byId.headerRow.value = bad;
    await upload("Code,Name\n");
    assert.deepStrictEqual([...run("lastTargetHead")], ["Code", "Name", "Extra"],
      `pending header "${bad}" must block target upload`);
  }
  // delayed read + header edited mid-read -> discarded
  byId.headerRow.value = "1";
  let release;
  const pending = byId.targetTpl.onchange({
    target: { files: [{ name: "t.csv", text: () => new Promise((r) => { release = () => r("Code,Name\n"); }) }], value: "x" },
  });
  await tick();
  byId.headerRow.value = "2abc";
  release();
  await pending;
  assert.deepStrictEqual([...run("lastTargetHead")], ["Code", "Name", "Extra"],
    "stale async target upload must not commit");
  // same file succeeds once header is legal again
  byId.headerRow.value = "1";
  await upload("Code,Name\n");
  assert.deepStrictEqual([...run("lastTargetHead")], ["Code", "Name"]);
}

// 4) Partial JSON merge prompt reports cumulative missing columns.
{
  const { run, alerts } = loadPage();
  run(`rawRows=[["Code","Name"],["1","Alice"]];rows=rawRows;setup();`);
  run(`applyRules([{header:"Missing1",required:true}])`);
  assert.match(alerts.at(-1), /Missing1/);
  run(`applyRules([{header:"Missing2",required:true}])`);
  assert.match(alerts.at(-1), /Missing1/);
  assert.match(alerts.at(-1), /Missing2/);
  assert.strictEqual(run("templateIssues.length"), 2);
}

// 5) New file/sheet with blank first row clears state and disables exports.
{
  const { run, byId } = loadPage();
  run(`$("demo").onclick();$("check").onclick()`);
  assert.strictEqual(byId.exportCsv.disabled, false);
  run(`rawRows=[[],["Code"],["1"]];rows=rawRows;setup();`);
  assert.strictEqual(byId.rulesCard.hidden, true);
  assert.strictEqual(byId.resultCard.hidden, true);
  assert.strictEqual(byId.exportCsv.disabled, true);
  assert.strictEqual(byId.exportJson.disabled, true);
  assert.strictEqual(byId.exportMarked.disabled, true);
  assert.strictEqual(run("lastErrors.length"), 0);
}

// 6) Industry template replaces, partial JSON merges (manual rule survives).
{
  const { run, industry } = loadPage();
  run(`rawRows=[["Customer","Mobile","Class"],["Alice","13800138000","A"]];rows=rawRows;setup();`);
  industry[0].onclick(); // Education: Class required
  run(`applyRules([{header:"Customer",required:true,unique:true,type:"text"}])`);
  const rules = JSON.parse(run("JSON.stringify(collectRules())"));
  assert.strictEqual(rules.find((r) => r.header === "Class").required, true);
  assert.strictEqual(rules.find((r) => r.header === "Customer").unique, true);
}

console.log("web_regressions: all passed");
