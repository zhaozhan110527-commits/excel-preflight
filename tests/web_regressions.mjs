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
      el.checked = false;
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
    if (sel.startsWith("#")) {
      // mimic browser: element exists only while present in innerHTML;
      // attribute quotes are normalized by the browser, so match by id only
      const id = sel.slice(1);
      if (!new RegExp(`id=["']${id}["']`).test(this._html)) return null;
      const self = this;
      return { remove() {
        self._html = self._html.replace(
          new RegExp(`<span[^>]*id=["']${id}["'][^>]*>[^<]*</span>`), "");
      } };
    }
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
      addEventListener: (type, fn) => { sandbox["_" + type + "Handler"] = fn; },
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
  return { ctx, run, byId, alerts, industry,
           dispatchChange: (target) => sandbox._changeHandler({ target }),
           dispatchInput: (target) => sandbox._inputHandler({ target }) };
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

// 7) Rule JSON async order: latest user operation wins per column,
//    uncovered columns still merge (partial-merge semantics preserved).
{
  const setupPage = () => {
    const page = loadPage();
    page.run(`rawRows=[["Code","Note","Score"],["1","a","50"],["1","b","60"]];rows=rawRows;setup();`);
    return page;
  };
  const delayedImport = (page, text) => {
    let release;
    const pending = page.byId.importTpl.onchange({
      target: { files: [{ name: "r.json", text: () => new Promise((r) => { release = () => r(text); }) }], value: "x" },
    });
    return { pending, release: async () => { await tick(); release(); await pending; } };
  };
  const fastImport = (page, text) =>
    page.byId.importTpl.onchange({ target: { files: [{ name: "r.json", text: async () => text }], value: "x" } });
  const ruleOf = (page, h) =>
    JSON.parse(page.run("JSON.stringify(collectRules())")).find((r) => r.header === h);

  // slow close-Unique, fast open-Unique -> stays open, duplicate reported
  {
    const page = setupPage();
    const slow = delayedImport(page, JSON.stringify([{ header: "Code", unique: false, type: "text" }]));
    await fastImport(page, JSON.stringify([{ header: "Code", unique: true, type: "text" }]));
    await slow.release();
    assert.strictEqual(ruleOf(page, "Code").unique, true);
    page.run(`$("check").onclick()`);
    assert.ok(page.run("lastErrors.length") >= 1, "duplicate must not be let through");
  }
  // slow open-Unique, fast close-Unique -> stays closed
  {
    const page = setupPage();
    const slow = delayedImport(page, JSON.stringify([{ header: "Code", unique: true, type: "text" }]));
    await fastImport(page, JSON.stringify([{ header: "Code", unique: false, type: "text" }]));
    await slow.release();
    assert.strictEqual(ruleOf(page, "Code").unique, false);
  }
  // slow max=90, fast max=40 -> 40
  {
    const page = setupPage();
    const slow = delayedImport(page, JSON.stringify([{ header: "Score", type: "number", max: 90 }]));
    await fastImport(page, JSON.stringify([{ header: "Score", type: "number", max: 40 }]));
    await slow.release();
    assert.strictEqual(ruleOf(page, "Score").max, 40);
  }
  // slow defines Code, fast defines only Note -> both retained
  {
    const page = setupPage();
    const slow = delayedImport(page, JSON.stringify([{ header: "Code", unique: true, type: "text" }]));
    await fastImport(page, JSON.stringify([{ header: "Note", required: true, type: "text" }]));
    await slow.release();
    assert.strictEqual(ruleOf(page, "Code").unique, true);
    assert.strictEqual(ruleOf(page, "Note").required, true);
  }
  // manual edit during slow read wins its column, other columns merge
  {
    const page = setupPage();
    const slow = delayedImport(page, JSON.stringify([
      { header: "Code", unique: false, type: "text" },
      { header: "Note", required: true, type: "text" }]));
    await tick();
    const trs = page.byId.rules.querySelector("tbody").children;
    trs[0].querySelector(".uniq").checked = true;
    page.dispatchChange({ closest: (sel) => (sel === "#rules" ? {} : sel === "tr" ? trs[0] : null) });
    await slow.release();
    assert.strictEqual(ruleOf(page, "Code").unique, true, "latest manual edit wins");
    assert.strictEqual(ruleOf(page, "Note").required, true, "uncovered column merges");
  }
  // slow valid + fast invalid -> slow still applies; slow invalid + fast valid -> fast stays
  {
    const page = setupPage();
    const slow = delayedImport(page, JSON.stringify([{ header: "Code", unique: true, type: "text" }]));
    await fastImport(page, JSON.stringify([{ header: "Code", uniqe: true }]));
    await slow.release();
    assert.strictEqual(ruleOf(page, "Code").unique, true);
  }
  {
    const page = setupPage();
    const slow = delayedImport(page, JSON.stringify([{ header: "Code", uniqe: true }]));
    await fastImport(page, JSON.stringify([{ header: "Code", unique: true, type: "text" }]));
    await slow.release();
    assert.strictEqual(ruleOf(page, "Code").unique, true);
  }
  // file switch during slow read discards it
  {
    const page = setupPage();
    const slow = delayedImport(page, JSON.stringify([{ header: "Code", unique: true, type: "text" }]));
    await tick();
    page.run(`$("demo").onclick()`);
    await slow.release();
    assert.match(page.alerts.at(-1), /discarded/);
  }
}

// 8) Real industry switch Education -> CRM leaves no Class residue.
{
  const { run, industry } = loadPage();
  run(`rawRows=[["Student ID","Name","Class","Customer","Mobile","Email","ID Card"],
       ["1","Alice","A","Alice","13800138000","a@x.com",""]];rows=rawRows;setup();`);
  industry[0].onclick(); // Education
  let rules = JSON.parse(run("JSON.stringify(collectRules())"));
  assert.strictEqual(rules.find((r) => r.header === "Class").required, true);
  industry[2].onclick(); // CRM
  rules = JSON.parse(run("JSON.stringify(collectRules())"));
  assert.strictEqual(rules.find((r) => r.header === "Class").required, false);
  assert.strictEqual(rules.find((r) => r.header === "Customer").required, true);
  assert.deepStrictEqual(
    JSON.parse(run("JSON.stringify(lastTemplateRules.map(r=>r.header))")),
    ["Customer", "Mobile", "Email", "ID Card"]);
  run(`$("check").onclick()`);
  assert.strictEqual(run("lastErrors.length"), 0);
}

// 9) Strict pending-header matrix across entry points + save/load round-trip
//    + target-template continuous-upload order.
{
  const page = loadPage();
  const { run, byId, industry } = page;
  run(`rawRows=[["Code","Name"],["1","Alice"],["2","Bob"]];rows=rawRows;setup();`);
  run(`applyRules([{header:"Code",unique:true,type:"text"}])`);
  run(`$("saveTpl").onclick()`);
  const rulesBefore = run("JSON.stringify(collectRules())");
  for (const bad of ["2abc", "2.5", "0", "", "abc", "1.5", "1abc", "-1", "01", "2", "99"]) {
    byId.headerRow.value = bad;
    industry.forEach((b) => b.onclick());
    byId.loadTpl.onclick();
    byId.check.onclick();
    await byId.importTpl.onchange({ target: { files: [{ name: "r.json",
      text: async () => JSON.stringify([{ header: "Name", required: true }]) }], value: "x" } });
    assert.strictEqual(run("JSON.stringify(collectRules())"), rulesBefore,
      `pending header "${bad}" must block every template entry point`);
    assert.strictEqual(run("appliedHeaderRow"), 1);
  }
  // save/load round-trip restores rules after a manual change
  byId.headerRow.value = "1";
  const trs = byId.rules.querySelector("tbody").children;
  trs[0].querySelector(".uniq").checked = false;
  byId.loadTpl.onclick();
  assert.strictEqual(trs[0].querySelector(".uniq").checked, true);
  // slow target A, fast target B, A finishes last -> B kept
  let release;
  const slowTarget = byId.targetTpl.onchange({ target: { files: [{ name: "a.csv",
    text: () => new Promise((r) => { release = () => r("Code\n"); }) }], value: "x" } });
  await tick();
  await byId.targetTpl.onchange({ target: { files: [{ name: "b.csv",
    text: async () => "Code,Name\n" }], value: "x" } });
  release();
  await slowTarget;
  assert.deepStrictEqual([...run("lastTargetHead")], ["Code", "Name"]);
}

// 10) Unfocused manual text edits, special column names, and slow-JSON
//     cross races with saved/industry templates.
{
  const delayedImport = (page, text) => {
    let release;
    const pending = page.byId.importTpl.onchange({
      target: { files: [{ name: "r.json", text: () => new Promise((r) => { release = () => r(text); }) }], value: "x" },
    });
    return { pending, release: async () => { await tick(); release(); await pending; } };
  };
  const fastImport = (page, text) =>
    page.byId.importTpl.onchange({ target: { files: [{ name: "r.json", text: async () => text }], value: "x" } });
  const typeIn = (page, rowIdx, cls, value) => {
    const trs = page.byId.rules.querySelector("tbody").children;
    const input = trs[rowIdx].querySelector(cls);
    input.value = value; input.type = "text";
    page.dispatchInput({ type: "text",
      closest: (sel) => (sel === "#rules" ? {} : sel === "tr" ? trs[rowIdx] : null) });
  };

  // slow max=90, user types 40 without blurring -> 40 kept, 45 reported,
  // uncovered Note rule still merges
  {
    const page = loadPage();
    page.run(`rawRows=[["Amount","Note"],["45","x"]];rows=rawRows;setup();`);
    const slow = delayedImport(page, JSON.stringify([
      { header: "Amount", type: "number", max: 90 },
      { header: "Note", required: true, type: "text" }]));
    await tick();
    typeIn(page, 0, ".max", "40");
    await slow.release();
    const trs = page.byId.rules.querySelector("tbody").children;
    assert.strictEqual(trs[0].querySelector(".max").value, "40");
    page.run(`$("check").onclick()`);
    assert.ok(page.run("lastErrors.length") >= 1, "45 above max 40 must be reported");
    const rules = JSON.parse(page.run("JSON.stringify(collectRules())"));
    assert.strictEqual(rules.find((r) => r.header === "Note").required, true);
  }
  // slow min / enum, typed without blur
  {
    const page = loadPage();
    page.run(`rawRows=[["Score","Gender"],["5","Unknown"]];rows=rawRows;setup();`);
    const slow = delayedImport(page, JSON.stringify([
      { header: "Score", type: "number", min: 0 },
      { header: "Gender", enum: ["Male", "Female", "Unknown"] }]));
    await tick();
    typeIn(page, 0, ".min", "10");
    typeIn(page, 1, ".enum", "Male,Female");
    await slow.release();
    page.run(`$("check").onclick()`);
    assert.strictEqual(page.run("lastErrors.length"), 2);
  }
  // special column names keep per-column priority
  for (const name of ["__proto__", "constructor", "prototype", "toString"]) {
    const page = loadPage();
    page.run(`rawRows=[[${JSON.stringify(name)},"Note"],["1","a"],["1","b"]];rows=rawRows;setup();`);
    const slow = delayedImport(page, JSON.stringify([{ header: name, unique: false, type: "text" }]));
    await fastImport(page, JSON.stringify([{ header: name, unique: true, type: "text" }]));
    await slow.release();
    const rules = JSON.parse(page.run("JSON.stringify(collectRules())"));
    assert.strictEqual(rules.find((r) => r.header === name).unique, true, name);
    page.run(`$("check").onclick()`);
    assert.ok(page.run("lastErrors.length") >= 1, name + " duplicate reported");
  }
  // slow JSON vs saved template / industry template (latest operation wins)
  {
    const page = loadPage();
    page.run(`rawRows=[["Code","Missing"],["1","x"],["1","y"]];rows=rawRows;setup();`);
    page.run(`localStorage.setItem("excel-preflight-template",
      JSON.stringify([{header:"Code",unique:true,type:"text"}]))`);
    const slow = delayedImport(page, JSON.stringify([
      { header: "Code", unique: false, type: "text" },
      { header: "Lost", required: true, type: "text" }]));
    await tick();
    page.byId.loadTpl.onclick();
    await slow.release();
    const rules = JSON.parse(page.run("JSON.stringify(collectRules())"));
    assert.strictEqual(rules.find((r) => r.header === "Code").unique, true);
    assert.ok(page.run("templateIssues.length") >= 1, "uncovered Lost still merges");
  }
  {
    const page = loadPage();
    page.run(`rawRows=[["Customer","Mobile","Email","ID Card","Code"],
      ["Alice","13800138000","a@x.com","","1"]];rows=rawRows;setup();`);
    const slow = delayedImport(page, JSON.stringify([
      { header: "Code", unique: true, type: "text" },
      { header: "Lost", required: true, type: "text" }]));
    await tick();
    page.industry[2].onclick(); // CRM replaces; pending JSON must not resurrect
    await slow.release();
    assert.deepStrictEqual(
      JSON.parse(page.run("JSON.stringify(lastTemplateRules.map(r=>r.header))")),
      ["Customer", "Mobile", "Email", "ID Card"]);
  }
}

// 11) Repeated edits show the stale-report hint only once.
{
  const page = loadPage();
  page.run(`rawRows=[["Amount"],["45"]];rows=rawRows;setup();$("check").onclick()`);
  const trs = page.byId.rules.querySelector("tbody").children;
  const input = trs[0].querySelector(".max");
  input.type = "text";
  for (const v of ["1", "12", "123", "1234", "12345"]) {
    input.value = v;
    page.dispatchInput({ type: "text",
      closest: (sel) => (sel === "#rules" ? {} : sel === "tr" ? trs[0] : null) });
  }
  page.dispatchChange({ closest: (sel) => (sel === "#rules" ? {} : sel === "tr" ? trs[0] : null) });
  const hints = page.byId.stats.innerHTML.split("Changed — run check again").length - 1;
  assert.strictEqual(hints, 1);
  assert.strictEqual(page.byId.exportCsv.disabled, true);
  page.run(`$("check").onclick()`);
  assert.ok(!page.byId.stats.innerHTML.includes("Changed — run check again"));
}

// 12) Editing rules after a clean check removes the stale success message.
{
  const page = loadPage();
  page.run(`rawRows=[["Amount"],["45"]];rows=rawRows;setup();$("check").onclick()`);
  assert.ok(page.byId.stats.innerHTML.includes("No issues found"));
  const trs = page.byId.rules.querySelector("tbody").children;
  const input = trs[0].querySelector(".max");
  input.type = "text"; input.value = "40";
  page.dispatchInput({ type: "text",
    closest: (sel) => (sel === "#rules" ? {} : sel === "tr" ? trs[0] : null) });
  assert.ok(!page.byId.stats.innerHTML.includes("No issues found"));
  assert.strictEqual(page.byId.stats.innerHTML.split("Changed — run check again").length - 1, 1);
  assert.strictEqual(page.byId.exportCsv.disabled, true);
  assert.strictEqual(page.byId.exportJson.disabled, true);
  assert.strictEqual(page.byId.exportMarked.disabled, true);
  page.run(`$("check").onclick()`);
  assert.strictEqual(page.run("lastErrors.length"), 1);
  assert.strictEqual(page.byId.exportCsv.disabled, false);
}

console.log("web_regressions: all passed");
