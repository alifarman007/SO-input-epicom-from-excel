/* SO Portal page: upload a customer order Excel file, show the order lines and the JSON.
   Plain JavaScript, no build step, no external requests. Server and file data never go into
   innerHTML: the DOM is built with createElement / textContent only. */
"use strict";

(() => {
  // ---------------------------------------------------------------- settings

  const API = { health: "/api/health", customers: "/api/customers", extract: "/api/extract" };
  const PAGE_ROWS = 1000;                  // table rows added per "Show more"
  const MAX_PROBLEMS = 200;                // items listed per problem group
  const COLOUR_LIMIT = 400 * 1024;         // colour the JSON only below this size
  const JSON_CHUNK_LINES = 400;            // JSON lines per block (matches .json-chunk in style.css)
  const UPLOAD_TIMEOUT_MS = 10 * 60 * 1000;
  const FETCH_TIMEOUT_MS = 8000;
  const MB = 1024 * 1024;

  // Built-in copy of GET /api/customers (default limit 50 MB), used until (or if) that call answers.
  const FALLBACK_CUSTOMERS = [
    { id: "amazon", name: "Amazon", file: "Order Commit file (sheet 'Vendor Central Excel Output')",
      extensions: [".xlsx", ".xlsm", ".xlsb", ".xls", ".ods"] },
    { id: "dunnes", name: "Dunnes Stores", file: "Order Commit file (PO sheets + SKU sheet)", extensions: [".xlsx", ".xlsm"] },
    { id: "walmart", name: "Walmart", file: "AEX file (Store Summary + Pack Details sheets)", extensions: [".xlsx", ".xlsm"] },
  ];
  // __proto__: null, so a key from the data such as "constructor" finds nothing.
  const TOTAL_LABELS = {
    __proto__: null, lines: "Order lines", quantity: "Units", styles: "Styles", delivery_dates: "Delivery dates",
    pos: "POs", undated_quantity: "Units without date",
  };
  const SOURCE_LABELS = { __proto__: null, STORE_IS: "Store IS", STORE_REPL: "Store REPL", ONLINE_REPL: "Online REPL" };
  const ICONS = { pass: "✓", warn: "!", error: "×", neutral: "–" };
  const nf = new Intl.NumberFormat("en-US");

  // ---------------------------------------------------------------- small helpers

  /** Create an element. props: className, text, on<event> functions; other keys become attributes. */
  function h(tag, props, ...children) {
    const el = document.createElement(tag);
    for (const [key, value] of Object.entries(props || {})) {
      if (value == null || value === false) continue;
      if (typeof value === "function") el.addEventListener(key.slice(2), value);
      else if (key === "className") el.className = value;
      else if (key === "text") el.textContent = value;
      else el.setAttribute(key, value === true ? "" : String(value));
    }
    for (const child of children.flat(Infinity)) {
      if (child != null && child !== false) el.append(child instanceof Node ? child : String(child));
    }
    return el;
  }

  const $ = (id) => document.getElementById(id);
  const isObject = (v) => v !== null && typeof v === "object" && !Array.isArray(v);
  const isPositive = (v) => typeof v === "number" && Number.isFinite(v) && v > 0;
  const plural = (n, one, many) => `${nf.format(n)} ${n === 1 ? one : many}`;
  const fmtMb = (mb) => `${nf.format(mb)} MB`;
  const extOf = (name) => { const m = /\.[^./\\]+$/.exec(name); return m ? m[0].toLowerCase() : ""; };
  const orList = (items) => (items.length < 2 ? items.join("")
    : `${items.slice(0, -1).join(", ")} or ${items[items.length - 1]}`);

  const quantityOf = (order) => (isObject(order) && Number.isFinite(Number(order.quantity)) ? Number(order.quantity) : 0);

  function fmtValue(v) {
    if (typeof v === "number") return Number.isFinite(v) ? nf.format(v) : String(v);
    if (v == null) return "—";
    return typeof v === "object" ? JSON.stringify(v) : String(v);
  }

  function fmtBytes(n) {
    if (n < 1024) return `${n} B`;
    if (n < MB) return `${(n / 1024).toFixed(n < 10240 ? 1 : 0)} KB`;
    return `${(n / MB).toFixed(1)} MB`;
  }

  const humanise = (key) => String(key).replace(/_/g, " ").trim().replace(/^./, (c) => c.toUpperCase());

  // ---------------------------------------------------------------- page elements and state

  const els = {
    health: $("health"), healthText: $("health-text"), api: $("api"), apiUrl: $("api-url"), apiCurl: $("api-curl"),
    upload: $("upload"), customerSet: $("customer-set"), customerOptions: $("customer-options"),
    customerHint: $("customer-hint"), drop: $("drop"), dropTypes: $("drop-types"), fileInput: $("file-input"),
    fileRow: $("file-row"), fileName: $("file-name"), fileSize: $("file-size"), fileNote: $("file-note"),
    runAgain: $("run-again"), cancel: $("cancel"), busy: $("busy"), busyText: $("busy-text"),
    busyHint: $("busy-hint"), bar: $("bar"), barFill: $("bar-fill"), resultArea: $("result-area"),
    banner: $("banner"), result: $("result"),
  };

  const state = {
    customers: FALLBACK_CUSTOMERS,
    maxMb: 50,
    file: null,          // the last chosen File, kept for "Run again" and customer changes
    fileIsFolder: false,
    busy: false,
    xhr: null,
    run: 0,              // run counter: late answers of an older run are ignored
    timer: 0,            // seconds counter while the server reads the workbook
    focusBack: null,     // element to give the focus back to after a run
    view: null,          // the report on screen (table and JSON state)
  };

  // ---------------------------------------------------------------- customers

  const customerById = (id) => state.customers.find((c) => c.id === id) || null;

  const selectedCustomer = () => (els.customerOptions.querySelector("input:checked") || { value: "auto" }).value;

  /** Extensions accepted for a customer id ("auto": all customers). */
  function extensionsFor(id) {
    const customer = customerById(id);
    const list = id === "auto" ? state.customers.flatMap((c) => c.extensions) : customer ? customer.extensions : [];
    return [...new Set(list)];
  }

  function renderCustomers() {
    const current = selectedCustomer();
    const options = [{ id: "auto", name: "Auto-detect" }, ...state.customers];
    const selected = options.some((c) => c.id === current) ? current : "auto";
    els.customerOptions.replaceChildren(...options.map((c) => h("label", { className: "seg-option" },
      h("input", { type: "radio", name: "customer", value: c.id, checked: c.id === selected }),
      h("span", { text: c.name }))));
    updateCustomerInfo();
  }

  function updateCustomerInfo() {
    const id = selectedCustomer();
    const customer = customerById(id);
    const exts = extensionsFor(id);
    els.customerHint.textContent = customer
      ? `Expected: ${customer.file || customer.name + " order file"}`
      : "The customer is recognised from the sheet names.";
    els.fileInput.accept = exts.join(",");
    const limit = `up to ${fmtMb(state.maxMb)}`.replace(/ /g, "\u00a0"); // keeps "up to 50 MB" on one line
    els.dropTypes.textContent = `${exts.join(" · ")} · ${limit}`;
  }

  function normaliseCustomers(data) {
    if (!isObject(data) || !Array.isArray(data.customers)) return null;
    const list = data.customers.filter((c) => isObject(c) && typeof c.id === "string" && c.id && c.id !== "auto")
      .map((c) => ({ id: c.id, name: String(c.name || c.id), file: String(c.file || ""),
        extensions: Array.isArray(c.extensions) ? c.extensions.map((e) => String(e).toLowerCase()) : [] }));
    return list.length ? list : null;
  }

  async function loadCustomers() {
    try {
      const res = await getJson(API.customers);
      const list = res.ok ? normaliseCustomers(res.data) : null;
      if (!list) return;
      state.customers = list;
      if (isPositive(res.data.max_upload_mb)) state.maxMb = res.data.max_upload_mb;
      renderCustomers();
    } catch (e) {
      // Keep the built-in list; the health indicator shows that the server is offline.
    }
  }

  // ---------------------------------------------------------------- server health

  async function getJson(url) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), FETCH_TIMEOUT_MS);
    try {
      const res = await fetch(url, { cache: "no-store", headers: { Accept: "application/json" }, signal: ctrl.signal });
      return { ok: res.ok, status: res.status, data: await res.json().catch(() => null) };
    } finally {
      clearTimeout(timer);
    }
  }

  function setHealth(kind, text, tip) {
    els.health.dataset.state = kind;
    els.healthText.textContent = text;
    els.health.title = tip;
  }

  /** Update the server indicator. Resolves true when the server answered. */
  async function refreshHealth() {
    let res = null;
    try { res = await getJson(API.health); } catch (e) { res = null; }
    if (!res || !res.ok || !isObject(res.data)) {
      setHealth("down", "Server offline", res
        ? `${location.origin}/api/health answered HTTP ${res.status}.`
        : `No answer from ${location.origin}. Start the portal server (so-portal).`);
      return false;
    }
    const data = res.data;
    if (isPositive(data.max_upload_mb) && data.max_upload_mb !== state.maxMb) {
      state.maxMb = data.max_upload_mb;
      updateCustomerInfo();
    }
    const customers = isObject(data.customers) ? data.customers : {};
    const notReady = Object.entries(customers).filter(([, c]) => isObject(c) && c.ready === false);
    if (data.status === "ok" && !notReady.length) {
      const master = isObject(customers.amazon) && isObject(customers.amazon.master) ? customers.amazon.master : {};
      const asins = typeof master.c_asins === "number" ? ` · Amazon master data: ${nf.format(master.c_asins)} C-ASINs` : "";
      setHealth("ok", "Server OK", `SO Portal ${data.version || ""}${asins} · Upload limit ${fmtMb(state.maxMb)}`);
      return true;
    }
    const id = notReady.length ? notReady[0][0] : "";
    const text = id === "amazon" ? "Amazon master data not loaded"
      : id ? `${(customerById(id) || { name: id }).name} not ready` : "Server degraded";
    const tip = notReady.map(([, c]) => String(c.error || "")).filter(Boolean).join("\n");
    setHealth("degraded", text, tip || "Some customers are not ready.");
    return true;
  }

  // ---------------------------------------------------------------- choosing a file

  const openPicker = () => { if (!state.busy) els.fileInput.click(); };

  function takeFiles(files, isFolder) {
    if (state.busy || !files.length) return;
    const file = files[0];
    state.file = file;
    state.fileIsFolder = Boolean(isFolder);
    els.upload.classList.add("has-file");
    els.fileRow.hidden = false;
    els.fileName.textContent = file.name || "(no name)";
    els.fileName.title = file.name || "";
    els.fileSize.textContent = fmtBytes(file.size);
    const note = files.length > 1 ? `${files.length} files were dropped; only the first one is used.` : "";
    els.fileNote.textContent = note;
    els.fileNote.hidden = !note;
    run();
  }

  const localError = (code, message, hint) => ({ code, message, hint: hint || null, id: null, local: true });

  function tooLarge(file) {
    return localError("FILE_TOO_LARGE", `'${file.name}' is ${fmtBytes(file.size)}; the limit is ${fmtMb(state.maxMb)}.`,
      "Delete unused sheets or rows and save it again, or ask the administrator to raise SO_PORTAL_MAX_UPLOAD_MB.");
  }

  /** Checks made in the browser before uploading. Returns an error, or null when the file may be sent. */
  function checkFile(file, customer) {
    const name = file.name || "upload.xlsx";
    if (state.fileIsFolder) {
      return localError("NOT_EXCEL", `'${name}' is a folder, not an Excel workbook.`,
        "Open the folder and choose the order file itself.");
    }
    if (name.startsWith("~$")) {
      return localError("NOT_EXCEL", `'${name}' is Excel's temporary lock file, not the workbook. Choose the file without '~$'.`,
        "Excel creates this small file while the workbook is open.");
    }
    const ext = extOf(name);
    const allowed = extensionsFor(customer);
    if (allowed.length && !allowed.includes(ext)) {
      const chosen = customerById(customer);
      if (chosen && extensionsFor("auto").includes(ext)) {
        return localError("UNSUPPORTED_FORMAT",
          `${chosen.name} files can only be read as ${orList(allowed)}; '${name}' is a ${ext} file.`,
          "Open it in Excel, use File > Save As > Excel Workbook (.xlsx) and upload the saved file.");
      }
      return localError("NOT_EXCEL", ext ? `'${name}' is a ${ext} file, not an Excel workbook.`
        : `'${name}' has no file extension, so it is not recognised as an Excel workbook.`,
      "Upload the order file as .xlsx (Excel workbook).");
    }
    if (file.size === 0) {
      return localError("EMPTY_FILE", `'${name}' is empty (0 bytes).`, "Open it in Excel, save it again and upload the saved file.");
    }
    if (file.size > state.maxMb * MB) return tooLarge(file);
    return null;
  }

  /** A chosen file that was changed, moved or deleted since cannot be read (and not uploaded) any more. */
  async function checkReadable(file) {
    try { await file.slice(0, 1).arrayBuffer(); return null; } catch (e) {
      return localError("FILE_NOT_READABLE",
        `'${file.name}' cannot be read any more: it was changed, moved or deleted after it was chosen.`, "Choose the file again.");
    }
  }

  // ---------------------------------------------------------------- running an extraction

  async function run() {
    const file = state.file;
    if (!file || state.busy) return;
    const customer = selectedCustomer();
    const runId = ++state.run;
    clearResult();
    let problem = checkFile(file, customer);
    if (!problem) {
      state.busy = true; // no second run during the quick read check
      problem = await checkReadable(file);
      state.busy = false;
    }
    if (runId !== state.run) return;
    if (problem) showError(problem);
    else upload(file, customer, runId);
  }

  function upload(file, customer, runId) {
    const form = new FormData();
    form.append("customer", customer);
    form.append("file", file, file.name);
    const xhr = new XMLHttpRequest();
    state.xhr = xhr;
    const finish = (handler) => () => {
      if (state.xhr !== xhr) return;
      state.xhr = null;
      setBusy(false);
      handler();
    };
    xhr.addEventListener("load", finish(() => handleResponse(xhr)));
    xhr.addEventListener("error", finish(() => handleNetworkError(file, runId)));
    xhr.addEventListener("abort", finish(showCancelled));
    xhr.addEventListener("timeout", finish(() => {
      showError({ code: "TIMEOUT", message: "The server took too long.",
        hint: "Try again. If it keeps happening, check that the portal server is still running." });
      refreshHealth();
    }));
    xhr.upload.addEventListener("progress", (e) => {
      if (state.xhr === xhr && e.lengthComputable && e.total) showUploadProgress(e.loaded / e.total);
    });
    xhr.upload.addEventListener("load", () => { if (state.xhr === xhr) showReading(); });
    setBusy(true);
    try {
      xhr.open("POST", API.extract);
      xhr.timeout = UPLOAD_TIMEOUT_MS;
      xhr.setRequestHeader("Accept", "application/json");
      xhr.send(form);
    } catch (e) {
      finish(() => handleNetworkError(file, runId))();
    }
  }

  function setBusy(on) {
    state.busy = on;
    clearInterval(state.timer);
    const active = document.activeElement;
    if (on) state.focusBack = active;
    els.customerSet.disabled = on;
    els.runAgain.disabled = on;
    els.drop.setAttribute("aria-disabled", String(on));
    els.cancel.hidden = !on;
    els.busy.hidden = !on;
    els.resultArea.setAttribute("aria-busy", String(on));
    if (on) {
      showUploadProgress(0);
      // A focused control that is now disabled loses the keyboard focus: hand it to Cancel.
      if (active && active.matches(":disabled")) els.cancel.focus();
      return;
    }
    const back = state.focusBack;
    state.focusBack = null;
    const lost = !document.activeElement || document.activeElement === document.body;
    if (lost && back && back !== els.cancel && back.isConnected && !back.matches(":disabled")) back.focus();
  }

  function showUploadProgress(fraction) {
    const pct = Math.max(0, Math.min(100, Math.floor(fraction * 100)));
    els.busyText.textContent = `Uploading… ${pct}%`;
    els.busyHint.textContent = "";
    els.bar.classList.remove("indeterminate");
    els.bar.setAttribute("aria-valuenow", String(pct));
    els.barFill.style.width = `${pct}%`;
  }

  function showReading() {
    const started = Date.now();
    els.bar.classList.add("indeterminate");
    els.bar.removeAttribute("aria-valuenow");
    els.barFill.style.width = "";
    els.busyHint.textContent = "Large Amazon files take a few seconds";
    const tick = () => {
      const seconds = Math.floor((Date.now() - started) / 1000);
      els.busyText.textContent = seconds ? `Reading the workbook… ${seconds} s` : "Reading the workbook…";
    };
    tick();
    clearInterval(state.timer);
    state.timer = setInterval(tick, 1000);
  }

  function handleResponse(xhr) {
    const status = xhr.status;
    const text = typeof xhr.responseText === "string" ? xhr.responseText : "";
    let body;
    try { body = JSON.parse(text); } catch (e) { body = undefined; }
    if (status === 200 && isObject(body) && Array.isArray(body.orders)) {
      try {
        showReport(body);
      } catch (e) {
        const why = e instanceof Error ? `${e.name}: ${e.message}` : String(e);
        showError({ code: "DISPLAY_ERROR", message: `The result could not be shown (${why}).`,
          hint: "The server's full answer is below.", raw: text, http: status });
      }
      return;
    }
    if (status !== 200 && isObject(body) && body.status === "ERROR" && isObject(body.error)
        && typeof body.error.code === "string") {
      const e = body.error;
      showError({ code: e.code, message: String(e.message || "The server could not read the file."),
        hint: e.hint ? String(e.hint) : null, id: e.id ? String(e.id) : null, envelope: body });
    } else {
      showError({ code: "UNEXPECTED_RESPONSE", message: `Unexpected response from the server (HTTP ${status}).`,
        hint: "Try again. If it keeps happening, open the portal directly (not through a proxy) and check the server log.",
        raw: text.length > 4000 ? `${text.slice(0, 4000)}\n…` : text, http: status });
    }
    refreshHealth();
  }

  async function handleNetworkError(file, runId) {
    showError({ code: "NETWORK_ERROR",
      message: "Cannot reach the portal server. Check that it is running (so-portal) and try again." });
    const reachable = await refreshHealth();
    if (!reachable || runId !== state.run || state.busy) return;
    // The server answers after all, so the upload itself broke off.
    if (file.size > state.maxMb * MB) {
      showError({ ...tooLarge(file), local: false });
    } else {
      showError({ code: "NETWORK_ERROR", message: "The connection to the portal server broke off while sending the file.",
        hint: "Try again. If the file was changed or moved since it was chosen, choose it again." });
    }
  }

  // ---------------------------------------------------------------- results

  function clearResult() {
    state.view = null;
    els.banner.className = "banner";
    els.banner.replaceChildren();
    els.result.replaceChildren();
  }

  function setBanner(kind, title, message, hint, id) {
    els.banner.className = `banner banner-${kind}`;
    els.banner.replaceChildren(
      h("span", { className: "banner-icon", "aria-hidden": "true" }, ICONS[kind]),
      h("div", { className: "banner-body" },
        h("p", { className: "banner-title" }, title),
        message ? h("p", { className: "banner-msg" }, message) : null,
        hint ? h("p", { className: "banner-hint" }, hint) : null,
        id ? h("p", { className: "banner-id" }, "Error id ", h("code", {}, id)) : null));
  }

  function showCancelled() {
    clearResult();
    setBanner("neutral", "Cancelled.", "Press Run again to read the file again, or choose another file.");
  }

  function showError(error) {
    clearResult();
    setBanner("error", `ERROR · ${error.code}`, error.message, error.hint, error.id);
    const parts = [];
    if (error.local) parts.push(h("p", { className: "note" }, "Checked in the browser: the file was not sent to the server."));
    if (error.envelope) parts.push(rawDetails("Response JSON", JSON.stringify(error.envelope, null, 2)));
    else if (error.raw) parts.push(rawDetails(`Response (HTTP ${error.http})`, error.raw));
    els.result.replaceChildren(...parts);
  }

  function rawDetails(title, text) {
    return h("details", { className: "raw" }, h("summary", {}, title), h("pre", { tabindex: "0" }, text));
  }

  function showReport(report) {
    const status = String(report.status || "");
    if (status === "PASS") setBanner("pass", "PASS — ready for the ERP", report.message);
    else setBanner("warn", `${status || "CHECK FAILED"} — check the problems below before using these lines`, report.message);
    const orders = report.orders;
    const view = {
      report, orders, cols: columnsFor(orders),
      allUnits: orders.reduce((sum, o) => sum + quantityOf(o), 0),
      matches: null, matchUnits: 0, query: "", shown: 0, search: null, jsonText: null, jsonShown: false,
    };
    state.view = view;
    els.result.replaceChildren(...[factsEl(view), undatedNote(orders), problemsEl(report), tabsEl(view)].filter(Boolean));
    renderRows(view, true);
  }

  function factsEl(view) {
    const report = view.report;
    const known = customerById(report.customer);
    const name = report.customer_name || (known && known.name) || report.customer || "—";
    const items = [
      fact("Customer", [String(name), report.detected === true ? h("span", { className: "pill" }, "auto-detected") : null],
        "fact-customer"),
      fact("File", String(report.file || (state.file && state.file.name) || "—"), "fact-file"),
    ];
    const totals = isObject(report.totals) ? report.totals : { lines: view.orders.length, quantity: view.allUnits };
    for (const [key, value] of Object.entries(totals)) {
      if (key === "undated_quantity" && !(Number(value) > 0)) continue;
      items.push(fact(TOTAL_LABELS[key] || humanise(key), fmtValue(value), "fact-num"));
    }
    return h("dl", { className: "facts" }, items);
  }

  const fact = (label, value, className) => h("div", { className: `fact ${className}` }, h("dt", {}, label), h("dd", {}, value));

  function undatedNote(orders) {
    let count = 0;
    for (const o of orders) if (isObject(o) && o.delivery_date == null) count += 1;
    return count ? h("p", { className: "note" }, `${plural(count, "line has", "lines have")} no delivery date in the file.`) : null;
  }

  // ---------------------------------------------------------------- problems

  function problemsEl(report) {
    const list = (v) => (Array.isArray(v) ? v : []);
    const errors = list(report.errors);
    const failures = isObject(report.validation) ? list(report.validation.failures) : [];
    const warnings = list(report.warnings);
    const groups = [];
    if (errors.length) groups.push(problemGroup("Errors", errors, "error", true));
    if (failures.length) groups.push(problemGroup("Check failures", failures, "error", true));
    if (warnings.length) groups.push(problemGroup("Warnings", warnings, "warn", warnings.length <= 5));
    return groups.length ? h("div", { className: "problems" }, groups) : null;
  }

  function problemGroup(title, items, kind, open) {
    const list = h("ul", { className: "issues" }, items.slice(0, MAX_PROBLEMS).map(issueEl));
    if (items.length > MAX_PROBLEMS) {
      list.append(h("li", { className: "issue-more" }, `${nf.format(items.length - MAX_PROBLEMS)} more — see the JSON`));
    }
    return h("details", { className: `group group-${kind}`, open },
      h("summary", {}, `${title} (${nf.format(items.length)})`), list);
  }

  function issueEl(item) {
    const it = isObject(item) ? item : { message: item };
    const badge = it.code != null ? String(it.code) : it.check != null ? `Check ${it.check}` : "Issue";
    const message = it.message != null ? String(it.message) : JSON.stringify(it);
    const where = whereText(it);
    return h("li", { className: "issue" },
      h("span", { className: "badge" }, badge),
      h("div", { className: "issue-text" },
        h("p", {}, message),
        where ? h("p", { className: "issue-where" }, where) : null));
  }

  /** "Sheet “X” · Rows 4, 9 · Cell G34 · C-ASIN B0… · 120 units" from the fields an item has. */
  function whereText(it) {
    const parts = [];
    if (it.sheet != null && it.sheet !== "") parts.push(`Sheet “${it.sheet}”`);
    const rows = Array.isArray(it.rows) && it.rows.length ? it.rows : it.row != null ? [it.row] : [];
    if (rows.length) {
      const more = rows.length > 10 ? ` +${nf.format(rows.length - 10)} more` : "";
      parts.push(`${rows.length > 1 ? "Rows" : "Row"} ${rows.slice(0, 10).join(", ")}${more}`);
    }
    if (it.cell != null && it.cell !== "") parts.push(`Cell ${it.cell}`);
    if (it.c_asin != null && it.c_asin !== "") parts.push(`C-ASIN ${it.c_asin}`);
    if (typeof it.quantity === "number") parts.push(plural(it.quantity, "unit", "units"));
    return parts.join(" · ");
  }

  // ---------------------------------------------------------------- tabs

  function tabsEl(view) {
    const tab = (id, label) => h("button", { type: "button", role: "tab", id: `tab-${id}`, className: "tab",
      "aria-controls": `panel-${id}` }, label);
    const panel = (id, content) => h("div", { role: "tabpanel", id: `panel-${id}`, className: "panel",
      "aria-labelledby": `tab-${id}` }, content);
    const tabs = [
      [tab("lines", `Order lines (${nf.format(view.orders.length)})`), panel("lines", linesView(view))],
      [tab("json", "JSON"), panel("json", jsonView(view))],
    ];
    const select = (index, focus) => {
      tabs.forEach(([t, p], i) => {
        t.setAttribute("aria-selected", String(i === index));
        t.tabIndex = i === index ? 0 : -1;
        p.hidden = i !== index;
      });
      if (index === 1) fillJson(view);
      if (focus) tabs[index][0].focus();
    };
    tabs.forEach(([t], i) => t.addEventListener("click", () => select(i, false)));
    const list = h("div", { className: "tabs", role: "tablist", "aria-label": "Result views" }, tabs.map(([t]) => t));
    list.addEventListener("keydown", (e) => {
      const current = tabs.findIndex(([t]) => t.getAttribute("aria-selected") === "true");
      const next = { ArrowRight: current + 1, ArrowLeft: current - 1, Home: 0, End: tabs.length - 1 }[e.key];
      if (next === undefined) return;
      e.preventDefault();
      select((next + tabs.length) % tabs.length, true);
    });
    select(0, false);
    return h("div", { className: "views" }, list, tabs.map(([, p]) => p));
  }

  // ---------------------------------------------------------------- order lines table

  function columnsFor(orders) {
    const has = (key) => orders.some((o) => isObject(o) && key in o);
    const cols = [];
    if (has("po")) cols.push({ key: "po", label: "PO" });
    if (has("source")) cols.push({ key: "source", label: "Source", display: (v) => SOURCE_LABELS[v] || v });
    cols.push({ key: "style", label: "Style" }, { key: "colour", label: "Colour" }, { key: "size", label: "Size" },
      { key: "delivery_date", label: "Delivery date" }, { key: "quantity", label: "Quantity", num: true });
    return cols;
  }

  function cellText(col, order) {
    const v = order[col.key];
    if (v == null || v === "") return null;
    if (col.num) return typeof v === "number" ? nf.format(v) : String(v);
    return String(col.display ? col.display(v) : v);
  }

  function rowEl(order, cols) {
    const tr = document.createElement("tr");
    for (const col of cols) {
      const td = tr.appendChild(document.createElement("td"));
      if (col.num) td.className = "num";
      const text = isObject(order) ? cellText(col, order) : null;
      if (text != null) td.textContent = text;
      else td.append(Object.assign(document.createElement("span"), { className: "none", textContent: "—" }));
    }
    return tr;
  }

  function linesView(view) {
    const filter = h("input", { type: "search", className: "filter", placeholder: "Filter: style, colour, size, date…",
      "aria-label": "Filter the order lines", autocomplete: "off", spellcheck: "false" });
    let timer = 0;
    filter.addEventListener("input", () => {
      clearTimeout(timer);
      timer = setTimeout(() => applyFilter(view, filter.value), 150);
    });
    view.caption = h("span", { className: "caption", "aria-live": "polite" });
    view.tbody = h("tbody");
    view.empty = h("p", { className: "table-empty", hidden: true });
    view.more = h("button", { type: "button", className: "btn more", hidden: true, onclick: () => renderRows(view, false) });
    const head = h("tr", {}, view.cols.map((c) => h("th", { scope: "col", className: c.num ? "num" : null }, c.label)));
    view.wrap = h("div", { className: "table-wrap", tabindex: "0", role: "region", "aria-label": "Order lines" },
      h("table", { className: "grid" }, h("thead", {}, head), view.tbody), view.empty);
    return [h("div", { className: "lines-tools" }, filter, view.caption), view.wrap, view.more];
  }

  /** Add the next page of matching rows (or start again when reset). */
  function renderRows(view, reset) {
    if (reset) {
      view.shown = 0;
      view.tbody.replaceChildren();
      view.wrap.scrollTop = 0;
    }
    const total = view.matches ? view.matches.length : view.orders.length;
    const end = Math.min(total, view.shown + PAGE_ROWS);
    const rows = document.createDocumentFragment();
    for (let i = view.shown; i < end; i += 1) {
      rows.append(rowEl(view.orders[view.matches ? view.matches[i] : i], view.cols));
    }
    view.tbody.append(rows);
    view.shown = end;
    const left = total - end;
    const moreHadFocus = document.activeElement === view.more;
    view.more.hidden = left <= 0;
    if (moreHadFocus && view.more.hidden) view.wrap.focus(); // keep the keyboard focus near the table
    view.more.textContent = `Show ${nf.format(Math.min(PAGE_ROWS, left))} more`;
    view.empty.hidden = total > 0;
    view.empty.textContent = view.orders.length ? `No lines match “${view.query}”.` : "No order lines in this file.";
    const units = view.matches ? view.matchUnits : view.allUnits;
    view.caption.textContent = `Showing ${nf.format(end)} of ${plural(total, "line", "lines")} · ${plural(units, "unit", "units")}`
      + (view.matches ? ` · filtered from ${nf.format(view.orders.length)}` : "");
  }

  /** Case-insensitive filter: every word must appear in one of the line's cells. */
  function applyFilter(view, value) {
    if (state.view !== view) return;
    view.query = value.trim();
    const words = view.query.toLowerCase().split(/\s+/).filter(Boolean);
    if (!words.length) {
      view.matches = null;
    } else {
      if (!view.search) view.search = view.orders.map((o) => searchText(o, view.cols));
      const matches = [];
      let units = 0;
      view.search.forEach((text, i) => {
        if (words.every((w) => text.includes(w))) {
          matches.push(i);
          units += quantityOf(view.orders[i]);
        }
      });
      view.matches = matches;
      view.matchUnits = units;
    }
    renderRows(view, true);
  }

  function searchText(order, cols) {
    if (!isObject(order)) return "";
    const parts = [];
    for (const col of cols) {
      const v = order[col.key];
      if (v == null) continue;
      parts.push(String(v));
      if (col.num || col.display) parts.push(cellText(col, order));
    }
    return parts.join("\u0001").toLowerCase(); // the separator keeps a word inside one cell
  }

  // ---------------------------------------------------------------- JSON view

  function jsonView(view) {
    view.pre = h("pre", { className: "json", tabindex: "0", "aria-label": "Response JSON" });
    view.size = h("span", { className: "muted json-size" });
    const status = h("span", { className: "copy-status", role: "status" });
    return [
      h("div", { className: "json-tools" },
        h("button", { type: "button", className: "btn", onclick: () => copyJson(view, status) }, "Copy JSON"),
        h("button", { type: "button", className: "btn", onclick: () => downloadJson(view) }, "Download JSON"),
        status, view.size),
      view.pre,
    ];
  }

  const jsonText = (view) => (view.jsonText != null ? view.jsonText : (view.jsonText = JSON.stringify(view.report, null, 2)));

  /** Fill the <pre> the first time the JSON tab is opened, in blocks of lines (see .json-chunk). */
  function fillJson(view) {
    if (view.jsonShown) return;
    view.jsonShown = true;
    const text = jsonText(view);
    view.size.textContent = fmtBytes(new Blob([text]).size);
    const colour = text.length < COLOUR_LIMIT;
    const lines = text.split("\n");
    for (let i = 0; i < lines.length; i += JSON_CHUNK_LINES) {
      const last = i + JSON_CHUNK_LINES >= lines.length;
      const part = lines.slice(i, i + JSON_CHUNK_LINES).join("\n") + (last ? "" : "\n");
      view.pre.append(h("span", { className: "json-chunk" }, colour ? colourJson(part) : part));
    }
  }

  const JSON_TOKEN = /("(?:[^"\\]|\\.)*")(\s*:)?|\b(?:true|false|null)\b|-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?/g;

  /** Light syntax colouring with text nodes and spans (never HTML). */
  function colourJson(text) {
    const out = document.createDocumentFragment();
    let last = 0;
    for (const m of text.matchAll(JSON_TOKEN)) {
      if (m.index > last) out.append(text.slice(last, m.index));
      const word = m[1] || m[0];
      const cls = m[1] ? (m[2] ? "j-key" : "j-str") : /^[tfn]/.test(word) ? "j-lit" : "j-num";
      const span = document.createElement("span");
      span.className = cls;
      span.textContent = word;
      out.append(span);
      if (m[2]) out.append(m[2]);
      last = m.index + m[0].length;
    }
    if (last < text.length) out.append(text.slice(last));
    return out;
  }

  async function copyJson(view, status) {
    const ok = await copyText(jsonText(view));
    clearTimeout(view.copyTimer);
    status.textContent = ok ? "Copied" : "Select the text and press Ctrl+C";
    if (ok) {
      view.copyTimer = setTimeout(() => { status.textContent = ""; }, 2500);
    } else {
      fillJson(view);
      window.getSelection().selectAllChildren(view.pre);
    }
  }

  /** Clipboard API where allowed (https or localhost), else a hidden textarea + execCommand. */
  async function copyText(text) {
    if (navigator.clipboard && window.isSecureContext) {
      try { await navigator.clipboard.writeText(text); return true; } catch (e) { /* try the textarea */ }
    }
    const active = document.activeElement;
    const area = h("textarea", { className: "clipboard", readonly: true, tabindex: "-1", "aria-hidden": "true" });
    area.value = text;
    document.body.append(area);
    area.select();
    let ok = false;
    try { ok = document.execCommand("copy"); } catch (e) { ok = false; }
    area.remove();
    if (active && typeof active.focus === "function") active.focus();
    return ok;
  }

  function downloadJson(view) {
    const url = URL.createObjectURL(new Blob([jsonText(view)], { type: "application/json" }));
    const link = h("a", { href: url, download: downloadName(view.report.file), hidden: true });
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  }

  /** "{stem of the file}_orders.json" with only characters Windows accepts in a file name. */
  function downloadName(file) {
    let stem = String(file || "").split(/[\\/]/).pop().replace(/\.[^.]*$/, "");
    stem = stem.replace(/[<>:"|?*\u0000-\u001f\u007f]/g, "_").replace(/[. ]+$/, "").trim().slice(0, 150);
    if (/^(con|prn|aux|nul|com\d|lpt\d)$/i.test(stem)) stem = `_${stem}`;
    return `${stem || "upload"}_orders.json`;
  }

  // ---------------------------------------------------------------- start

  function init() {
    const origin = /^https?:/.test(location.origin) ? location.origin : "http://127.0.0.1:8000";
    els.apiUrl.textContent = `${origin}${API.extract}`;
    els.apiCurl.textContent = `curl -F "file=@order.xlsx" -F "customer=auto" ${origin}${API.extract}`;
    renderCustomers();

    els.customerOptions.addEventListener("change", () => {
      updateCustomerInfo();
      if (state.file && !state.busy) run();
    });
    els.drop.addEventListener("click", openPicker);
    els.drop.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") { e.preventDefault(); openPicker(); }
    });
    els.fileInput.addEventListener("change", () => {
      const files = Array.from(els.fileInput.files || []);
      els.fileInput.value = ""; // so choosing the same file again starts a new run
      takeFiles(files, false);
    });
    els.runAgain.addEventListener("click", () => run());
    els.cancel.addEventListener("click", () => { if (state.xhr) state.xhr.abort(); });

    // A file dropped anywhere on the page is taken; the browser never opens it itself.
    const hasFiles = (e) => Boolean(e.dataTransfer) && Array.from(e.dataTransfer.types || []).includes("Files");
    let dragTimer = 0;
    window.addEventListener("dragover", (e) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
      e.dataTransfer.dropEffect = state.busy ? "none" : "copy";
      document.body.classList.toggle("dragging", !state.busy);
      clearTimeout(dragTimer);
      dragTimer = setTimeout(() => document.body.classList.remove("dragging"), 700);
    });
    window.addEventListener("drop", (e) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
      clearTimeout(dragTimer);
      document.body.classList.remove("dragging");
      const files = Array.from(e.dataTransfer.files || []);
      const item = e.dataTransfer.items && e.dataTransfer.items[0];
      const entry = item && typeof item.webkitGetAsEntry === "function" ? item.webkitGetAsEntry() : null;
      takeFiles(files, Boolean(entry && entry.isDirectory));
    });

    // API panel: Escape or a click outside closes it.
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && els.api.open) { els.api.open = false; els.api.querySelector("summary").focus(); }
    });
    document.addEventListener("click", (e) => { if (els.api.open && !els.api.contains(e.target)) els.api.open = false; });

    loadCustomers();
    refreshHealth();
  }

  init();
})();
