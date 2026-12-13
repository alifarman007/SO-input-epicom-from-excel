/* SO Portal page: upload a customer order Excel file, show the order lines, assign each line to one of
   the buyer's file numbers, and give the JSON (with file_no on every line). Walmart only: its file has
   in-store dates; a pop-up on Assign asks for the days gap that gives the delivery dates.
   Every column of the order lines has a filter (Excel's way: type to search its values, tick the ones to show).
   Plain JavaScript, no build step, no external requests. Server and file data never go into
   innerHTML: the DOM is built with createElement / textContent only. */
"use strict";

(() => {
  // ---------------------------------------------------------------- settings

  const API = { health: "/api/health", customers: "/api/customers", extract: "/api/extract",
    fileNumbers: "/api/file-numbers" };
  const PAGE_ROWS = 1000;                  // table rows added per "Show more"
  const PREVIEW_ROWS = 100;                // rows drawn while a column filter pop-up is open (each tick redraws them)
  const MAX_PROBLEMS = 200;                // items listed per problem group
  const COLOUR_LIMIT = 400 * 1024;         // colour the JSON only below this size
  const JSON_CHUNK_LINES = 400;            // JSON lines per block (matches .json-chunk in style.css)
  const UPLOAD_TIMEOUT_MS = 10 * 60 * 1000;
  const FETCH_TIMEOUT_MS = 8000;
  const FILE_LIST_TIMEOUT_MS = 30000;      // the server waits up to 20 s for the CIMS file list service
  const MAX_PICK_OPTIONS = 500;            // file numbers listed at once in the picker (type to narrow)
  const MAX_FILTER_VALUES = 500;           // values listed at once in a column filter (type to narrow)
  const BLANK = "\u0000";                  // a column filter's key for an empty cell, listed as "(Blanks)"
  const MB = 1024 * 1024;
  const DAY_MS = 24 * 60 * 60 * 1000;
  // Customers whose file gives the in-store date, not the delivery date: delivery date = in-store date minus the
  // days gap. The pop-up on Assign starts with this many days.
  const DAYS_GAP = { __proto__: null, walmart: 80 };
  const MAX_DAYS_GAP = 365;

  // Built-in copy of GET /api/customers (default limit 50 MB), used until (or if) that call answers.
  // A customer with file2 (Uniqlo) sends two files; the page then takes both.
  const FALLBACK_CUSTOMERS = [
    { id: "amazon", name: "Amazon", file: "Order Commit file (sheet 'Vendor Central Excel Output')", file2: "",
      extensions: [".xlsx", ".xlsm", ".xlsb", ".xls", ".ods"] },
    { id: "dunnes", name: "Dunnes Stores", file: "Order Commit file (PO sheets + SKU sheet)", file2: "",
      extensions: [".xlsx", ".xlsm"] },
    { id: "walmart", name: "Walmart", file: "AEX file (Store Summary + Pack Details sheets)", file2: "",
      extensions: [".xlsx", ".xlsm"] },
    { id: "uniqlo", name: "Uniqlo", file: "Raw Material Order List Report (sheet 'ExcelOut(Color)')",
      file2: "Finished Goods Order List (sheet 'ExcelOut(PO)')", extensions: [".xlsx", ".xlsm", ".xls"] },
  ];
  // __proto__: null, so a key from the data such as "constructor" finds nothing.
  const TOTAL_LABELS = {
    __proto__: null, lines: "Order lines", quantity: "Units", styles: "Styles", delivery_dates: "Delivery dates",
    pos: "POs", undated_quantity: "Units without date", order_plans: "Order plans",
  };
  const FILE_LABELS = { __proto__: null, raw_material: "Raw material file", finished_goods: "Finished goods file" };
  const SOURCE_LABELS = { __proto__: null, STORE_IS: "Store IS", STORE_REPL: "Store REPL", ONLINE_REPL: "Online REPL" };
  // the File no column: its values are the page's file numbers (view.fileNo), not a field of the order line
  const FILE_COL = { key: "file_no", label: "File no", file: true };
  const ICONS = { pass: "✓", warn: "!", error: "×", neutral: "–" };
  const nf = new Intl.NumberFormat("en-US");
  const collator = new Intl.Collator("en", { numeric: true, sensitivity: "base" }); // "9" before "10"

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
  /** "Finished Goods Order List (sheet 'ExcelOut(PO)')" -> "Finished Goods Order List". */
  const fileLabel = (file) => String(file || "").split(" (")[0];
  const sameFile = (a, b) => a.name === b.name && a.size === b.size && a.lastModified === b.lastModified;

  // Dates are "YYYY-MM-DD" texts, counted in UTC so that a clock change never moves a date.
  const isIsoDate = (v) => typeof v === "string" && /^\d{4}-\d{2}-\d{2}$/.test(v) && Number.isFinite(Date.parse(v));
  const daysBefore = (iso, days) => new Date(Date.parse(iso) - days * DAY_MS).toISOString().slice(0, 10);
  const daysBetween = (from, to) => Math.round((Date.parse(to) - Date.parse(from)) / DAY_MS);
  const popupOpen = () => Boolean(document.querySelector("dialog[open]"));

  // ---------------------------------------------------------------- page elements and state

  const els = {
    health: $("health"), healthText: $("health-text"), api: $("api"), apiUrl: $("api-url"), apiCurl: $("api-curl"),
    upload: $("upload"), customerSet: $("customer-set"), customerOptions: $("customer-options"),
    customerHint: $("customer-hint"), drop: $("drop"), dropTitle: $("drop-title"), dropTypes: $("drop-types"),
    fileInput: $("file-input"),
    fileRow: $("file-row"), fileName: $("file-name"), fileSize: $("file-size"), fileNote: $("file-note"),
    runAgain: $("run-again"), cancel: $("cancel"), busy: $("busy"), busyText: $("busy-text"),
    busyHint: $("busy-hint"), bar: $("bar"), barFill: $("bar-fill"), resultArea: $("result-area"),
    banner: $("banner"), result: $("result"),
  };

  const state = {
    customers: FALLBACK_CUSTOMERS,
    maxMb: 50,
    files: [],           // the chosen File(s), at most 2, kept for "Run again" and customer changes
    dropped: 0,          // how many files were chosen (for the "only the first … used" note)
    fileIsFolder: false,
    busy: false,
    xhr: null,
    run: 0,              // run counter: late answers of an older run are ignored
    timer: 0,            // seconds counter while the server reads the workbook
    focusBack: null,     // element to give the focus back to after a run
    view: null,          // the report on screen (table, file numbers and JSON state)
    customer: "",        // the customer of the last run: a cancelled customer change goes back to it
    fileLists: new Map(), // file numbers loaded in this visit, per "customer|buyer" (Reload asks again)
    buyers: new Map(),   // per customer: the buyer name the user asked for (when not the default one)
    colf: null,          // the column filter pop-up that is open (one at a time)
  };

  // ---------------------------------------------------------------- customers

  const customerById = (id) => state.customers.find((c) => c.id === id) || null;
  const needsTwo = (id) => { const c = customerById(id); return Boolean(c && c.file2); };

  // The page has no Auto-detect: the user picks the customer ("" until then). The API still accepts "auto".
  const selectedCustomer = () => (els.customerOptions.querySelector("input:checked") || { value: "" }).value;

  /** Extensions accepted for a customer id ("auto" or "" = none chosen yet: all customers). */
  function extensionsFor(id) {
    const customer = customerById(id);
    const list = id === "auto" || id === "" ? state.customers.flatMap((c) => c.extensions)
      : customer ? customer.extensions : [];
    return [...new Set(list)];
  }

  function renderCustomers() {
    const current = selectedCustomer();
    const options = state.customers;
    const selected = options.some((c) => c.id === current) ? current : "";
    els.customerOptions.replaceChildren(...options.map((c) => h("label", { className: "seg-option" },
      h("input", { type: "radio", name: "customer", value: c.id, checked: c.id === selected }),
      h("span", { text: c.name }))));
    updateCustomerInfo();
  }

  function updateCustomerInfo() {
    const id = selectedCustomer();
    const customer = customerById(id);
    const exts = extensionsFor(id);
    const two = needsTwo(id);
    els.customerHint.textContent = !customer ? "Choose the customer first."
      : two ? `Expected: 2 files: ${customer.file} + ${customer.file2}`
        : `Expected: ${customer.file || customer.name + " order file"}`;
    els.fileInput.accept = exts.join(",");
    els.fileInput.multiple = two;
    els.dropTitle.replaceChildren(two ? `Drop both ${customer.name} files here, or ` : "Drop the Excel file here, or ",
      h("span", { className: "link" }, "click to choose"));
    // keeps "up to 50 MB" on one line
    const limit = `up to ${fmtMb(state.maxMb)}${two ? " each" : ""}`.replace(/ /g, "\u00a0");
    els.dropTypes.textContent = `${exts.join(" · ")} · ${limit}`;
    showFiles();
  }

  function normaliseCustomers(data) {
    if (!isObject(data) || !Array.isArray(data.customers)) return null;
    const list = data.customers.filter((c) => isObject(c) && typeof c.id === "string" && c.id && c.id !== "auto")
      .map((c) => ({ id: c.id, name: String(c.name || c.id), file: String(c.file || ""), file2: String(c.file2 || ""),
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

  async function getJson(url, timeoutMs = FETCH_TIMEOUT_MS) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), timeoutMs);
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
    if (state.busy || popupOpen() || !files.length) return;
    if (!confirmDiscard()) return;           // keep the file numbers assigned on screen
    let list = files.slice(0, 2);
    // A two-file customer (Uniqlo): a single file is added to the one already chosen.
    if (needsTwo(selectedCustomer()) && files.length === 1 && state.files.length === 1 && !isFolder
        && !state.fileIsFolder && !sameFile(state.files[0], files[0])) {
      list = [state.files[0], files[0]];
    }
    state.files = list;
    state.dropped = Math.max(files.length, list.length);
    state.fileIsFolder = Boolean(isFolder);
    els.upload.classList.add("has-file");
    els.fileRow.hidden = false;
    showFiles();
    run();
  }

  /** The chosen file(s) in the file row, with a note when more files were chosen than the customer uses. */
  function showFiles() {
    if (!state.files.length) return;
    const used = needsTwo(selectedCustomer()) ? 2 : 1;
    const shown = state.files.slice(0, used);
    els.fileName.textContent = shown.map((f) => f.name || "(no name)").join("  +  ");
    els.fileName.title = shown.map((f) => f.name || "").join("\n");
    els.fileSize.textContent = shown.map((f) => fmtBytes(f.size)).join(" + ");
    const note = state.dropped > used
      ? `${state.dropped} files were chosen; only the first ${used === 1 ? "one is" : "two are"} used.` : "";
    els.fileNote.textContent = note;
    els.fileNote.hidden = !note;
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
    const files = state.files;
    if (!files.length || state.busy) return;
    const customer = selectedCustomer();
    const runId = ++state.run;
    state.customer = customer;
    clearResult();
    if (!customer) {
      const names = files.map((f) => `'${f.name}'`).join(" and ");
      setBanner("warn", "Choose the customer", files.length > 1
        ? `${names} are ready. Click the customer above and they are read at once.`
        : `${names} is ready. Click the customer above and it is read at once.`);
      return;
    }
    const two = needsTwo(customer);
    if (two && files.length < 2) {
      const c = customerById(customer);
      setBanner("warn", "Add the second file", `${c.name} needs two files: the ${fileLabel(c.file)} and the `
        + `${fileLabel(c.file2)}. '${files[0].name}' is ready; drop or choose the other one.`);
      return;
    }
    const send = files.slice(0, two ? 2 : 1);
    let problem = null;
    for (const file of send) problem = problem || checkFile(file, customer);
    if (!problem) {
      state.busy = true; // no second run during the quick read check
      for (const file of send) problem = problem || await checkReadable(file);
      state.busy = false;
    }
    if (runId !== state.run) return;
    if (problem) showError(problem);
    else upload(send, customer, runId);
  }

  /** POST the file(s): 'file', and 'file2' for a two-file customer (Uniqlo; the server tells them apart). */
  function upload(files, customer, runId) {
    const form = new FormData();
    form.append("customer", customer);
    form.append("file", files[0], files[0].name);
    if (files[1]) form.append("file2", files[1], files[1].name);
    const xhr = new XMLHttpRequest();
    state.xhr = xhr;
    const finish = (handler) => () => {
      if (state.xhr !== xhr) return;
      state.xhr = null;
      setBusy(false);
      handler();
    };
    xhr.addEventListener("load", finish(() => handleResponse(xhr)));
    xhr.addEventListener("error", finish(() => handleNetworkError(files, runId)));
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
      finish(() => handleNetworkError(files, runId))();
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

  async function handleNetworkError(files, runId) {
    showError({ code: "NETWORK_ERROR",
      message: "Cannot reach the portal server. Check that it is running (so-portal) and try again." });
    const reachable = await refreshHealth();
    if (!reachable || runId !== state.run || state.busy) return;
    // The server answers after all, so the upload itself broke off.
    const big = files.find((f) => f.size > state.maxMb * MB);
    if (big) {
      showError({ ...tooLarge(big), local: false });
    } else {
      showError({ code: "NETWORK_ERROR", message: "The connection to the portal server broke off while sending the file.",
        hint: "Try again. If the file was changed or moved since it was chosen, choose it again." });
    }
  }

  // ---------------------------------------------------------------- results

  function clearResult() {
    state.view = null;
    closeColumnFilter(true, false);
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
    const daysGap = DAYS_GAP[report.customer] || 0;  // 0: the file gives the delivery date itself
    const orders = daysGap ? report.orders.map(inStoreLine) : report.orders;
    const cols = columnsFor(orders);
    const view = {
      report, orders, daysGap, cols,
      fcols: [...cols, FILE_COL],  // the columns with a filter
      colFilters: new Map(),       // column key -> Set of the values shown (BLANK: empty cells); no entry: not filtered
      allUnits: orders.reduce((sum, o) => sum + quantityOf(o), 0),
      matches: null, matchUnits: 0, query: "", shown: 0, search: null,
      // file numbers: fileNo[i] is the file number of orders[i] (null = not assigned yet)
      fileNo: new Array(orders.length).fill(null),
      selected: new Uint8Array(orders.length), selectedCount: 0, anchor: -1,
      show: "all",                 // all | todo (no file number) | done (with a file number)
      rowEls: new Map(),           // order index -> its <tr>, for the rows on screen
      assigned: 0, usage: new Map(), // lines with a file number; per file number: {lines, units}
      picked: null, undo: null,
      list: { state: "idle", buyer: "", numbers: [], error: null, ticket: 0 },
      ui: {},
      // version: +1 per change of the file numbers; JSON text / JSON tab / Copy or Download are at a version
      version: 0, jsonVersion: -1, jsonText: null, shownVersion: -1, savedVersion: 0,
    };
    state.view = view;
    els.result.replaceChildren(...[factsEl(view), undatedNote(view), problemsEl(report), tabsEl(view)].filter(Boolean));
    renderRows(view, true);
    updateFilterUi(view);
    if (orders.length) {
      updateProgress(view);
      loadFileNumbers(view, state.buyers.get(String(report.customer || "")) || "", false);
    }
  }

  /** A Walmart line as the page keeps it: the date in the file is the in-store date; the delivery date is
      set together with the file number. */
  function inStoreLine(order) {
    if (!isObject(order)) return order;
    return Object.fromEntries(Object.entries(order).flatMap(([key, value]) =>
      (key === "delivery_date" ? [[key, null], ["in_store_date", value]] : [[key, value]])));
  }

  function factsEl(view) {
    const report = view.report;
    const known = customerById(report.customer);
    const name = report.customer_name || (known && known.name) || report.customer || "—";
    const items = [
      fact("Customer", [String(name), report.detected === true ? h("span", { className: "pill" }, "auto-detected") : null],
        "fact-customer"),
    ];
    if (isObject(report.files)) {          // two files (Uniqlo): one fact per file
      for (const [key, value] of Object.entries(report.files)) {
        items.push(fact(FILE_LABELS[key] || humanise(key), String(value || "—"), "fact-file"));
      }
    } else {
      items.push(fact("File", String(report.file || (state.files[0] && state.files[0].name) || "—"), "fact-file"));
    }
    const totals = isObject(report.totals) ? report.totals : { lines: view.orders.length, quantity: view.allUnits };
    for (const [key, value] of Object.entries(totals)) {
      if (key === "undated_quantity" && !(Number(value) > 0)) continue;
      const label = view.daysGap && key === "delivery_dates" ? "In-store dates" : TOTAL_LABELS[key] || humanise(key);
      items.push(fact(label, fmtValue(value), "fact-num"));
    }
    return h("dl", { className: "facts" }, items);
  }

  const fact = (label, value, className) => h("div", { className: `fact ${className}` }, h("dt", {}, label), h("dd", {}, value));

  function undatedNote(view) {
    const [key, name] = view.daysGap ? ["in_store_date", "in-store date"] : ["delivery_date", "delivery date"];
    let count = 0;
    for (const o of view.orders) if (isObject(o) && o[key] == null) count += 1;
    return count ? h("p", { className: "note" }, `${plural(count, "line has", "lines have")} no ${name} in the file.`) : null;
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
    if (typeof it.file === "string" && FILE_LABELS[it.file]) parts.push(FILE_LABELS[it.file]);
    if (it.sheet != null && it.sheet !== "") parts.push(`Sheet “${it.sheet}”`);
    const rows = Array.isArray(it.rows) && it.rows.length ? it.rows : it.row != null ? [it.row] : [];
    if (rows.length) {
      const more = rows.length > 10 ? ` +${nf.format(rows.length - 10)} more` : "";
      parts.push(`${rows.length > 1 ? "Rows" : "Row"} ${rows.slice(0, 10).join(", ")}${more}`);
    }
    if (it.cell != null && it.cell !== "") parts.push(`Cell ${it.cell}`);
    if (it.c_asin != null && it.c_asin !== "") parts.push(`C-ASIN ${it.c_asin}`);
    if (it.order_plan_number != null && it.order_plan_number !== "") parts.push(`Order plan ${it.order_plan_number}`);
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
    if (has("order_plan_number")) cols.push({ key: "order_plan_number", label: "Order plan" });
    if (has("source")) cols.push({ key: "source", label: "Source", display: (v) => SOURCE_LABELS[v] || v });
    cols.push({ key: "style", label: "Style" }, { key: "colour", label: "Colour" }, { key: "size", label: "Size" });
    if (has("in_store_date")) cols.push({ key: "in_store_date", label: "In-store date" });
    cols.push({ key: "delivery_date", label: "Delivery date" }, { key: "quantity", label: "Quantity", num: true });
    return cols;
  }

  function cellText(col, order) {
    const v = order[col.key];
    if (v == null || v === "") return null;
    if (col.num) return typeof v === "number" ? nf.format(v) : String(v);
    return String(col.display ? col.display(v) : v);
  }

  /** One table row: a selection box, the line's cells, and its file number (the last column). */
  function rowEl(view, index) {
    const order = view.orders[index];
    const tr = document.createElement("tr");
    tr.dataset.i = String(index);
    const sel = tr.appendChild(document.createElement("td"));
    sel.className = "sel";
    const box = sel.appendChild(document.createElement("input"));
    box.type = "checkbox";
    box.checked = view.selected[index] === 1;
    const what = isObject(order) ? [order.style, order.colour, order.size].filter((v) => v != null && v !== "").join(" ") : "";
    box.setAttribute("aria-label", `Select line ${nf.format(index + 1)}${what ? `: ${what}` : ""}`);
    if (box.checked) tr.className = "is-selected";
    for (const col of view.cols) {
      const td = tr.appendChild(document.createElement("td"));
      if (col.num) td.className = "num";
      setCell(td, isObject(order) ? cellText(col, order) : null);
    }
    const file = tr.appendChild(document.createElement("td"));
    file.className = "file-cell";
    setFileCell(file, view.fileNo[index]);
    view.rowEls.set(index, tr);
    return tr;
  }

  function setCell(td, text) {
    if (text != null) td.textContent = text;
    else td.replaceChildren(Object.assign(document.createElement("span"), { className: "none", textContent: "—" }));
  }

  function setFileCell(td, fileNo) {
    td.replaceChildren(fileNo ? h("span", { className: "file-tag" }, fileNo)
      : h("span", { className: "none", title: "No file number yet" }, "—"));
  }

  function linesView(view) {
    const ui = view.ui;
    const filter = h("input", { type: "search", className: "filter", placeholder: "Filter: style, colour, size, date, file no…",
      "aria-label": "Filter the order lines", autocomplete: "off", spellcheck: "false" });
    let timer = 0;
    filter.addEventListener("input", () => {
      clearTimeout(timer);
      timer = setTimeout(() => { view.query = filter.value.trim(); applyFilter(view); }, 150);
    });
    ui.filter = filter;
    // which lines: all, the ones still without a file number, or the ones with one
    ui.showSeg = h("div", { className: "seg seg-sm", role: "radiogroup", "aria-label": "Lines to show" },
      [["all", "All"], ["todo", "Without file no"], ["done", "With file no"]].map(([value, label]) =>
        h("label", { className: "seg-option" },
          h("input", { type: "radio", name: "show-lines", value, checked: value === view.show }),
          h("span", { "data-label": label }, label))));
    ui.showSeg.addEventListener("change", (e) => {
      if (e.target.name !== "show-lines") return;
      view.show = e.target.value;
      applyFilter(view);
    });
    view.caption = h("span", { className: "caption", "aria-live": "polite" });
    view.tbody = h("tbody");
    view.tbody.addEventListener("click", (e) => onRowClick(view, e));
    view.tbody.addEventListener("mousedown", (e) => { if (e.shiftKey) e.preventDefault(); }); // Shift+click: no text selection
    view.empty = h("p", { className: "table-empty", hidden: true });
    view.more = h("button", { type: "button", className: "btn more", hidden: true, onclick: () => renderRows(view, false) });
    ui.headBox = h("input", { type: "checkbox", "aria-label": "Select all lines shown" });
    ui.headBox.addEventListener("click", () => toggleAllShown(view));
    ui.colfButtons = new Map();    // column key -> its filter button in the header
    ui.chips = h("div", { className: "colf-chips", hidden: true });   // the column filters in use
    const head = h("tr", {}, h("th", { scope: "col", className: "sel" }, ui.headBox),
      view.cols.map((c) => headCell(view, c, c.num ? "num" : null)),
      headCell(view, FILE_COL, "file-cell"));
    view.wrap = h("div", { className: "table-wrap", tabindex: "0", role: "region", "aria-label": "Order lines" },
      h("table", { className: "grid grid-select" }, h("thead", {}, head), view.tbody), view.empty);
    return [view.orders.length ? assignPanel(view) : null,
      h("div", { className: "lines-tools" }, h("div", { className: "lines-find" }, filter, ui.showSeg), view.caption),
      ui.chips, view.wrap, view.more];
  }

  /** A column heading with its filter button (none when the file has no lines). The heading is named by its
      label only, so a screen reader does not read the button's name with every cell of the column. */
  function headCell(view, col, className) {
    if (!view.orders.length) return h("th", { scope: "col", className }, col.label);
    const id = `colh-${col.key}`;
    return h("th", { scope: "col", className, "aria-labelledby": id },
      h("span", { className: "th-in" }, h("span", { id }, col.label), filterButton(view, col)));
  }

  /** Add the next page of matching rows (or start again when reset). */
  function renderRows(view, reset) {
    if (reset) {
      // scrollTop first: setting it lays the page out, and with the rows already gone that layout would see a
      // much shorter page and pull the window up (a jump of hundreds of pixels when scrolled to the bottom)
      view.wrap.scrollTop = 0;
      view.shown = 0;
      view.tbody.replaceChildren();
      view.rowEls.clear();
    }
    const total = view.matches ? view.matches.length : view.orders.length;
    // while a column filter pop-up is open every tick redraws the table: a short first page keeps that quick
    // on a big file; closing the pop-up draws the full page (closeColumnFilter)
    const page = reset && state.colf && state.colf.view === view ? PREVIEW_ROWS : PAGE_ROWS;
    const end = Math.min(total, view.shown + page);
    const rows = document.createDocumentFragment();
    for (let i = view.shown; i < end; i += 1) {
      rows.append(rowEl(view, view.matches ? view.matches[i] : i));
    }
    view.tbody.append(rows);
    view.shown = end;
    const left = total - end;
    const moreHadFocus = document.activeElement === view.more;
    view.more.hidden = left <= 0;
    if (moreHadFocus && view.more.hidden) view.wrap.focus(); // keep the keyboard focus near the table
    view.more.textContent = `Show ${nf.format(Math.min(PAGE_ROWS, left))} more`;
    view.empty.hidden = total > 0;
    view.empty.textContent = emptyText(view);
    const units = view.matches ? view.matchUnits : view.allUnits;
    view.caption.textContent = `Showing ${nf.format(end)} of ${plural(total, "line", "lines")} · ${plural(units, "unit", "units")}`
      + (view.matches ? ` · filtered from ${nf.format(view.orders.length)}` : "");
    view.caption.title = view.caption.textContent;            // (cut short while a filter pop-up is open)
    updateAssignUi(view);
  }

  function emptyText(view) {
    if (!view.orders.length) return "No order lines in this file.";
    const columns = view.colFilters.size;
    if (!view.query && !columns) {
      if (view.show === "todo") return "Every line has a file number.";
      if (view.show === "done") return "No line has a file number yet.";
    }
    const among = { todo: " among the lines without a file number", done: " among the lines with a file number" }[view.show] || "";
    const what = [view.query ? `“${view.query}”` : "", columns ? (columns === 1 ? "the column filter" : "the column filters") : ""]
      .filter(Boolean).join(" and ");
    return `No lines match ${what}${among}.`;
  }

  /** The filter box, the All / Without file no / With file no switch and the column filters. */
  function applyFilter(view) {
    if (state.view !== view) return;
    if (!view.query && view.show === "all" && !view.colFilters.size) {
      view.matches = null;
    } else {
      const pass = linePredicate(view, null);
      const matches = [];
      let units = 0;
      for (let i = 0; i < view.orders.length; i += 1) {
        if (!pass(i)) continue;
        matches.push(i);
        units += quantityOf(view.orders[i]);
      }
      view.matches = matches;
      view.matchUnits = units;
    }
    // (the Shift+click anchor is kept even when its line is hidden: rangeOfRows then takes the clicked line
    // alone, and when a filter shows the line again a Shift+click gives the range as expected)
    renderRows(view, true);
    updateFilterUi(view);
  }

  /** A test of line i: the filter box (every word must appear in one of the line's cells, its file number
      included; case is ignored), the All / Without / With file no switch, and every column filter except
      ``skipKey``'s (a column's own filter lists the values that the other filters leave). */
  function linePredicate(view, skipKey) {
    const words = view.query.toLowerCase().split(/\s+/).filter(Boolean);
    if (words.length && !view.search) view.search = view.orders.map((o) => searchText(o, view.cols));
    const filters = view.fcols.filter((c) => c.key !== skipKey && view.colFilters.has(c.key))
      .map((c) => [c, view.colFilters.get(c.key)]);
    const { show, fileNo, search } = view;
    return (i) => {
      const no = fileNo[i];
      if ((show === "todo" && no) || (show === "done" && !no)) return false;
      if (words.length) {
        const text = no ? `${search[i]}\u0001${no.toLowerCase()}` : search[i];
        if (!words.every((w) => text.includes(w))) return false;
      }
      for (const [col, keys] of filters) if (!keys.has(filterKey(view, col, i))) return false;
      return true;
    };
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

  // ---------------------------------------------------------------- column filters (Excel's way)
  // Every column heading has a filter button. Its pop-up lists the column's values among the lines the other
  // filters leave, with their line counts: type to search them, tick the ones to show. The table follows at once;
  // OK (Enter, or a click outside) keeps the filter, Cancel (Escape) puts back the one there was before.

  /** The value of line i in a column, as the column filter keeps it (an empty cell is BLANK). */
  function filterKey(view, col, i) {
    const order = view.orders[i];
    const v = col.file ? view.fileNo[i] : isObject(order) ? order[col.key] : null;
    return v == null || v === "" ? BLANK : String(v);
  }

  /** A value as the table writes it: "1,200", "Store IS", "(Blanks)". */
  function keyLabel(col, key) {
    if (key === BLANK) return "(Blanks)";
    if (col.num) { const n = Number(key); return Number.isFinite(n) ? nf.format(n) : key; }
    return col.display ? String(col.display(key)) : key;
  }

  /** Letter sizes in wearing order (XXS, XS, S, M, L, XL, XXL, 3XL; also "X-Small", "Medium", "3x-Large";
      "XS(4/5)" counts as XS), before every other size; the other sizes ("31", "44W x 28L") keep their natural order. */
  function sizeRank(label) {
    const m = /^(?:(\d)\s*X|(X*))[\s.-]*(SMALL|MEDIUM|LARGE|S|M|L)(?![A-Z])/i.exec(String(label).trim());
    if (!m) return 1000;
    const x = m[1] ? Number(m[1]) : m[2].length;
    const letter = m[3][0].toUpperCase();
    if (letter === "M") return x ? 1000 : 100;
    return letter === "S" ? 99 - x : 101 + x;
  }

  /** The values of a column among the lines that every other filter leaves, with their line counts: numbers
      as numbers, dates in date order, sizes in size order, other text A to Z with 9 before 10, "(Blanks)" last. */
  function columnValues(view, col) {
    const pass = linePredicate(view, col.key);
    const byKey = new Map();
    for (let i = 0; i < view.orders.length; i += 1) {
      if (!pass(i)) continue;
      const key = filterKey(view, col, i);
      const entry = byKey.get(key);
      if (entry) entry.count += 1;
      else byKey.set(key, { key, label: keyLabel(col, key), count: 1 });
    }
    const values = [...byKey.values()].sort((a, b) => {
      if (a.key === BLANK || b.key === BLANK) return (a.key === BLANK) - (b.key === BLANK);
      if (col.num) { const d = Number(a.key) - Number(b.key); if (d) return d; }
      if (col.key === "size") { const d = sizeRank(a.label) - sizeRank(b.label); if (d) return d; }
      return collator.compare(a.label, b.label);
    });
    values.forEach((v, n) => {
      v.n = n;
      v.text = `${v.label}\u0001${v.key === BLANK ? "" : v.key}`.toLowerCase(); // found by what the table shows or the file has
    });
    return values;
  }

  const sameSet = (a, b) => a.size === b.size && [...a].every((k) => b.has(k));

  /** Set (Set of keys) or remove (null) a column's filter and show the lines again. */
  function setFilter(view, key, keys) {
    if (keys) view.colFilters.set(key, keys);
    else view.colFilters.delete(key);
    applyFilter(view);
  }

  /** "Black, Navy, Olive +2 more" (at most ``max`` values written out). */
  function filterSummary(col, keys, max) {
    const labels = [...keys].map((k) => keyLabel(col, k));
    if (!labels.length) return "nothing ticked";
    return labels.length > max ? `${labels.slice(0, max).join(", ")} +${nf.format(labels.length - max)} more` : labels.join(", ");
  }

  const SVG_NS = "http://www.w3.org/2000/svg";

  /** The funnel icon (lucide "funnel"); filled when the column is filtered (style.css). */
  function funnelIcon() {
    const svg = document.createElementNS(SVG_NS, "svg");
    for (const [k, v] of [["class", "colf-icon"], ["viewBox", "0 0 24 24"], ["aria-hidden", "true"], ["focusable", "false"]]) {
      svg.setAttribute(k, v);
    }
    svg.appendChild(document.createElementNS(SVG_NS, "path")).setAttribute("d", "M10 20a1 1 0 0 0 .553.895l2 1A1 1 0 0 0 "
      + "14 21v-7a2 2 0 0 1 .517-1.341L21.74 4.67A1 1 0 0 0 21 3H3a1 1 0 0 0-.742 1.67l7.225 7.989A2 2 0 0 1 10 14z");
    return svg;
  }

  /** A held Enter must not press the button again and again (open, close, open…). */
  const noRepeat = (e) => { if (e.key === "Enter" && e.repeat) e.preventDefault(); };

  function filterButton(view, col) {
    const button = h("button", { type: "button", className: "colf-btn", "aria-haspopup": "dialog", "aria-expanded": "false",
      onkeydown: noRepeat }, funnelIcon());
    button.addEventListener("click", (e) => {
      if (e.detail > 1) return;                // the 2nd click of a double-click: the pop-up stays as the 1st left it
      if (state.colf && state.colf.button === button) closeColumnFilter(true, true);
      else openColumnFilter(view, col, null);
    });
    view.ui.colfButtons.set(col.key, button);
    return button;
  }

  /** The filter buttons (a filtered column's is blue, its heading too) and the row of filters in use above
      the table, each with × to remove it, and Clear all. */
  function updateFilterUi(view) {
    const ui = view.ui;
    if (!ui.chips) return;
    const chips = [];
    for (const col of view.fcols) {
      const keys = view.colFilters.get(col.key);
      const button = ui.colfButtons.get(col.key);
      if (button) {
        button.classList.toggle("is-on", Boolean(keys));
        button.closest("th").classList.toggle("is-filtered", Boolean(keys));
        button.title = keys ? `${col.label} filter: ${filterSummary(col, keys, 10)}` : `Filter ${col.label}`;
        button.setAttribute("aria-label", keys ? `Filter ${col.label} (filtered)` : `Filter ${col.label}`);
      }
      if (!keys) continue;
      chips.push(h("span", { className: "colf-chip" },
        h("button", { type: "button", className: "colf-chip-text", "data-key": col.key, "aria-haspopup": "dialog",
          "aria-expanded": "false", title: `${col.label}: ${filterSummary(col, keys, 20)}. Click to change.`,
          onkeydown: noRepeat, onclick: (e) => openColumnFilter(view, col, e.currentTarget) },
        h("span", { className: "colf-chip-col" }, `${col.label}:`), ` ${filterSummary(col, keys, 3)}`),
        h("button", { type: "button", className: "colf-chip-x", title: `Remove the ${col.label} filter`,
          "aria-label": `Remove the ${col.label} filter`, onclick: (e) => removeColumnFilters(view, [col.key], e) }, "×")));
    }
    // While a pop-up is open the chips row stays as it is (it is redrawn when the pop-up closes): a row that came,
    // went or wrapped at each tick would move the table, its funnel and the pop-up under the pointer.
    if (state.colf && state.colf.view === view) return;
    ui.chips.hidden = !chips.length;
    ui.chips.replaceChildren(...(chips.length ? [h("span", { className: "colf-chips-label" }, "Filtered by"), ...chips,
      h("button", { type: "button", className: "link-btn colf-clear-all", "aria-label": "Clear all column filters",
        onclick: (e) => removeColumnFilters(view, [...view.colFilters.keys()], e) }, "Clear all")] : []));
  }

  /** × on a filter (keys: its column), or Clear all (keys: every filtered column). With the keyboard, the focus
      goes to the filter that takes the removed one's place, else to the funnel of the (first) removed column;
      with the mouse it stays put, so the page does not scroll. */
  function removeColumnFilters(view, keys, e) {
    const chip = e && e.currentTarget ? e.currentTarget.closest(".colf-chip") : null;
    const index = chip ? [...view.ui.chips.querySelectorAll(".colf-chip")].indexOf(chip) : -1;
    const first = view.fcols.find((c) => keys.includes(c.key));
    closeColumnFilter(true, false);
    for (const key of keys) view.colFilters.delete(key);
    applyFilter(view);
    if (!e || e.detail !== 0) return;                 // a mouse click (detail = click count); 0: Enter or Space
    const left = [...view.ui.chips.querySelectorAll(".colf-chip-text")];
    const next = left.length ? left[Math.min(Math.max(index, 0), left.length - 1)] : first && view.ui.colfButtons.get(first.key);
    if (next) next.focus();
  }

  // ---- the pop-up (one at a time: state.colf)

  /** Open the pop-up of a column: from its funnel (opener null) or from its chip above the table (opener: that
      chip, which gets the focus back). It always sits at the column's funnel, scrolled into view first. */
  function openColumnFilter(view, col, opener) {
    closeColumnFilter(true, false);
    const button = view.ui.colfButtons.get(col.key);
    if (state.view !== view || !button) return;
    const b = button.getBoundingClientRect();                // (opened from its chip, the funnel may be out of sight)
    const box = view.wrap.getBoundingClientRect();
    if (b.left < box.left || b.right > box.right || b.top < 0 || b.bottom > window.innerHeight) {
      button.scrollIntoView({ block: "center", inline: "nearest" });
    }
    const values = columnValues(view, col);
    const before = view.colFilters.get(col.key) || null;
    const start = new Set(values.filter((v) => !before || before.has(v.key)).map((v) => v.key));
    const pop = { view, col, button, values, before, start, checked: new Set(start), search: "", matching: values,
      timer: 0, frame: 0, fromChip: Boolean(opener) };
    pop.searchEl = h("input", { type: "search", className: "input colf-search", placeholder: `Search ${col.label.toLowerCase()}…`,
      "aria-label": `Search the ${col.label} values`, autocomplete: "off", spellcheck: "false" });
    pop.all = h("input", { type: "checkbox" });
    pop.allText = h("span", { className: "colf-val" });
    // tabindex -1: a list that scrolls is not a Tab stop of its own (the browser makes scrollers focusable)
    pop.list = h("ul", { className: "colf-list", tabindex: "-1", "aria-label": `${col.label} values` });
    pop.note = h("p", { className: "colf-note", hidden: true });
    pop.clear = h("button", { type: "button", className: "btn btn-quiet colf-clear", disabled: !before,
      title: `Show every ${col.label.toLowerCase()} again`, onclick: () => {
        clearTimeout(pop.timer);                       // a search typed just before does not count any more
        pop.timer = 0;
        setFilter(view, col.key, null);
        closeColumnFilter(true, true);
      } }, "Clear filter");
    pop.cancel = h("button", { type: "button", className: "btn", onclick: () => closeColumnFilter(false, true) }, "Cancel");
    pop.ok = h("button", { type: "button", className: "btn btn-primary", onclick: () => okColumnFilter(pop) }, "OK");
    // tabindex -1: a press on the pop-up's text or padding (or a disabled button) keeps the focus inside it, so
    // Escape, Enter and Tab go on working
    pop.el = h("div", { className: "colf", role: "dialog", tabindex: "-1", "aria-label": `Filter ${col.label}` },
      h("p", { className: "colf-title" }, `Filter ${col.label}`,
        h("span", { className: "colf-sub" }, plural(values.length, "value", "values"))),
      pop.searchEl,
      h("label", { className: "colf-all" }, pop.all, pop.allText),
      pop.list, pop.note,
      h("div", { className: "colf-foot" }, pop.clear, pop.cancel, pop.ok));

    pop.searchEl.addEventListener("input", () => {
      clearTimeout(pop.timer);
      pop.timer = setTimeout(() => applySearch(pop), 150);
    });
    pop.all.addEventListener("change", () => {
      for (const v of pop.matching) {
        if (pop.all.checked) pop.checked.add(v.key);
        else pop.checked.delete(v.key);
      }
      for (const box of pop.list.querySelectorAll("input")) box.checked = pop.all.checked;
      updateAllBox(pop);
      previewFilter(pop);
    });
    pop.list.addEventListener("change", (e) => {
      const v = pop.values[Number(e.target.dataset.n)];
      if (!v) return;
      if (e.target.checked) pop.checked.add(v.key);
      else pop.checked.delete(v.key);
      updateAllBox(pop);
      previewFilter(pop);
    });
    pop.el.addEventListener("keydown", (e) => onFilterKey(pop, e));
    pop.el.addEventListener("focusout", (e) => {
      // the column's own button: its click closes the pop-up; a mouse press outside: its click does (init)
      const to = e.relatedTarget;
      if (!to || pop.el.contains(to) || button.contains(to) || pop.pressed || state.colf !== pop) return;
      closeColumnFilter(true, false);
    });
    pop.onScroll = (e) => { if (!pop.el.contains(e.target)) schedulePlace(pop); };   // (not the list's own scrolling)
    pop.onResize = () => schedulePlace(pop);
    // the page above the table can change height while the pop-up is open (chips row, file numbers card)
    pop.observer = typeof ResizeObserver === "function" ? new ResizeObserver(pop.onResize) : null;

    // The columns keep their widths while the pop-up is open: the table sizes its columns to the rows it shows,
    // so without this the funnels (and the pop-up at one of them) would move at every tick.
    pop.heads = [...view.wrap.querySelectorAll("thead th")];
    const widths = pop.heads.map((th) => th.getBoundingClientRect().width);
    pop.heads.forEach((th, k) => { th.style.width = `${widths[k]}px`; });
    // …and the table and its tab keep their height: a tick that leaves few lines (or takes "Show more" away)
    // would otherwise make the page shorter, the window would be pulled up and the funnel would jump away
    pop.panel = view.wrap.closest(".panel") || view.wrap;
    for (const el of new Set([view.wrap, pop.panel])) el.style.minHeight = `${el.getBoundingClientRect().height}px`;
    // …and the caption keeps its box: a longer text ("… · filtered from 10,234") could wrap the row above the
    // table and push the table down (the whole text is in its tooltip)
    const cap = view.caption.getBoundingClientRect();
    Object.assign(view.caption.style, { width: `${cap.width}px`, height: `${cap.height}px` });
    view.caption.classList.add("is-frozen");

    state.colf = pop;
    renderFilterValues(pop);
    document.body.append(pop.el);
    placeColumnFilter(pop);
    if (state.colf !== pop) return;                           // its funnel could not be shown: closed again
    window.addEventListener("scroll", pop.onScroll, true);
    window.addEventListener("resize", pop.onResize);
    if (pop.observer) {
      pop.observer.observe(els.result);
      pop.observer.observe(view.wrap.firstChild);             // the table: its width changes with a scroll bar
    }
    button.setAttribute("aria-expanded", "true");
    button.classList.add("is-open");
    // (closing the pop-up before may have redrawn the chips: the chip of this column as it is now)
    const chip = opener ? chipOf(view, col.key) : null;
    if (chip) chip.setAttribute("aria-expanded", "true");
    pop.searchEl.focus();
  }

  /** The chip of a filtered column in the row above the table, or null. */
  const chipOf = (view, key) => (view.ui.chips ? view.ui.chips.querySelector(`.colf-chip-text[data-key="${CSS.escape(key)}"]`) : null);

  /** OK (the button, or Enter): a search typed just before counts; with nothing ticked the pop-up stays open. */
  function okColumnFilter(pop) {
    if (pop.timer) applySearch(pop);
    if (!pop.ok.disabled) closeColumnFilter(true, true);
  }

  /** Close the pop-up. keep: the filter stays as ticked (with nothing ticked: as before); else as before.
      refocus: give the focus back to what opened it (the column's chip, else its funnel). */
  function closeColumnFilter(keep, refocus) {
    const pop = state.colf;
    if (!pop) return;
    if (keep && pop.timer) applySearch(pop);                // typed, not searched yet: what was typed counts
    state.colf = null;
    clearTimeout(pop.timer);
    cancelAnimationFrame(pop.frame);
    window.removeEventListener("scroll", pop.onScroll, true);
    window.removeEventListener("resize", pop.onResize);
    if (pop.observer) pop.observer.disconnect();
    for (const th of pop.heads) th.style.width = "";        // the columns size to their rows again
    pop.view.wrap.style.minHeight = "";
    pop.panel.style.minHeight = "";
    Object.assign(pop.view.caption.style, { width: "", height: "" });
    pop.view.caption.classList.remove("is-frozen");
    const hadFocus = pop.el.contains(document.activeElement);
    pop.el.remove();
    pop.button.setAttribute("aria-expanded", "false");
    pop.button.classList.remove("is-open");
    const { view, col } = pop;
    if (state.view === view) {
      const now = view.colFilters.get(col.key) || null;
      if ((!keep || (now && !now.size)) && now !== pop.before) setFilter(view, col.key, pop.before);
      // the ticks drew a short page (PREVIEW_ROWS): draw the full one now
      const total = view.matches ? view.matches.length : view.orders.length;
      if (view.shown < Math.min(total, PAGE_ROWS)) renderRows(view, true);
      updateFilterUi(view);                                 // the chips row, left as it was while the pop-up was open
    }
    const lost = !document.activeElement || document.activeElement === document.body;
    if (!refocus || !(hadFocus || lost)) return;
    const back = (pop.fromChip && chipOf(view, col.key)) || pop.button;
    if (back.isConnected) back.focus();
  }

  /** Put the pop-up back at its funnel in the next frame (after a scroll, a resize, or a change above the table). */
  function schedulePlace(pop) {
    if (pop.frame) return;
    pop.frame = requestAnimationFrame(() => { pop.frame = 0; if (state.colf === pop) placeColumnFilter(pop); });
  }

  /** The search box was changed. Excel's way: the values found are ticked, the others not; an empty box
      gives back the ticks there were when the pop-up opened. */
  function applySearch(pop) {
    clearTimeout(pop.timer);
    pop.timer = 0;
    const search = pop.searchEl.value.trim();
    if (search === pop.search) return;
    pop.search = search;
    const words = search.toLowerCase().split(/\s+/).filter(Boolean);
    pop.matching = words.length ? pop.values.filter((v) => words.every((w) => v.text.includes(w))) : pop.values;
    pop.checked = words.length ? new Set(pop.matching.map((v) => v.key)) : new Set(pop.start);
    renderFilterValues(pop);
    previewFilter(pop);
  }

  /** The table shows what is ticked now (live). */
  function previewFilter(pop) {
    const { view, col } = pop;
    let next;
    if (!pop.values.length) next = pop.before;    // the other filters leave no lines: nothing to choose, keep it
    else if (!pop.search && sameSet(pop.checked, pop.start)) next = pop.before;     // as it was
    else if (pop.values.every((v) => pop.checked.has(v.key))) next = null;           // all ticked: no filter
    else next = new Set(pop.values.filter((v) => pop.checked.has(v.key)).map((v) => v.key));
    if ((view.colFilters.get(col.key) || null) !== next) setFilter(view, col.key, next);
    pop.clear.disabled = !(pop.before || view.colFilters.has(col.key));   // a filter to clear (also a live one)
  }

  /** The values found by the search (at most MAX_FILTER_VALUES of them), each with its box and line count. */
  function renderFilterValues(pop) {
    const shown = pop.matching.slice(0, MAX_FILTER_VALUES);
    const hadFocus = pop.list.contains(document.activeElement);  // a value box that is about to be redrawn
    pop.list.replaceChildren(...shown.map((v) => h("li", {}, h("label", { className: "colf-opt", title: v.label },
      // the boxes are one stop for Tab: ↑ ↓ move between them (onFilterKey); the name says what the count is
      h("input", { type: "checkbox", tabindex: "-1", "data-n": v.n, checked: pop.checked.has(v.key),
        "aria-label": `${v.label}, ${plural(v.count, "line", "lines")}` }),
      h("span", { className: v.key === BLANK ? "colf-val none" : "colf-val" }, v.label),
      h("span", { className: "colf-n", title: plural(v.count, "line", "lines"), "aria-hidden": "true" }, nf.format(v.count))))));
    const more = pop.matching.length - shown.length;
    const label = pop.col.label.toLowerCase();
    pop.note.textContent = !pop.values.length ? "No lines: the other filters leave none."
      : !pop.matching.length ? `No ${label} contains “${pop.search}”.`
        : more > 0 ? `${nf.format(more)} more: type to narrow the list.` : "";
    pop.note.hidden = !pop.note.textContent;
    updateAllBox(pop);
    if (hadFocus) pop.el.focus({ preventScroll: true });       // the focus stays in the pop-up (Escape, Enter, ↓)
  }

  /** "Select all" (ticked, half or not), and OK only when something is ticked. */
  function updateAllBox(pop) {
    let on = 0;
    for (const v of pop.matching) if (pop.checked.has(v.key)) on += 1;
    const total = pop.matching.length;
    pop.all.checked = total > 0 && on === total;
    pop.all.indeterminate = on > 0 && on < total;
    pop.all.disabled = !total;
    pop.allText.textContent = `${pop.search ? "Select all found" : "Select all"} (${nf.format(total)})`;
    pop.ok.disabled = !pop.checked.size;
    pop.ok.title = pop.checked.size ? "" : "Tick at least one value";
  }

  /** Enter: OK. Escape: Cancel. ↑ ↓ (Home End, Page Up Page Down): from the search box through Select all and the
      values. Tab stays inside. */
  function onFilterKey(pop, e) {
    // the pop-up itself or its list has the focus after a press on their text, padding or scroll bar
    const outer = e.target === pop.el || e.target === pop.list;
    if (e.key === "Escape") {
      e.preventDefault();
      e.stopPropagation();
      closeColumnFilter(false, true);
    } else if (e.key === "Enter" && e.target.tagName !== "BUTTON") {
      e.preventDefault();
      if (!e.repeat) okColumnFilter(pop);             // a held Enter: once
    } else if (["ArrowDown", "ArrowUp", "Home", "End", "PageDown", "PageUp"].includes(e.key)) {
      const boxes = [pop.all, ...pop.list.querySelectorAll("input")].filter((b) => !b.disabled);
      const inSearch = e.target === pop.searchEl;
      const at = inSearch || outer ? -1 : boxes.indexOf(e.target);
      if (at < 0 && !inSearch && !outer) return;
      if (inSearch && e.key !== "ArrowDown") return;  // Home, End… move the caret in the search box
      e.preventDefault();
      if (pop.timer) applySearch(pop);
      const page = 8;
      const next = { ArrowDown: at + 1, ArrowUp: at - 1, Home: 0, End: boxes.length - 1,
        PageDown: Math.min(at + page, boxes.length - 1), PageUp: Math.max(at - page, 0) }[e.key];
      if (next < 0) pop.searchEl.focus();
      else if (next < boxes.length) boxes[next].focus();
    } else if (e.key === "Tab") {
      // the value boxes are skipped by Tab (tabindex -1), so these are the stops; the first and last wrap round
      const stops = [pop.searchEl, pop.all, pop.clear, pop.cancel, pop.ok].filter((el) => !el.disabled);
      if (outer || e.target === (e.shiftKey ? stops[0] : stops[stops.length - 1])) {
        e.preventDefault();
        (e.shiftKey ? stops[stops.length - 1] : stops[0]).focus();
      }
    }
  }

  /** Under the button (or above it when there is more room there), inside the window. In a window too low for
      either, over the heading, as tall as the window. When the button has gone out of sight (the table scrolled
      sideways, the page scrolled, a smaller window) the pop-up closes, keeping the filter. */
  function placeColumnFilter(pop) {
    const el = pop.el;
    const r = pop.button.getBoundingClientRect();
    const box = pop.view.wrap.getBoundingClientRect();
    if (r.right <= box.left || r.left >= box.right || r.bottom <= 0 || r.top >= window.innerHeight) {
      closeColumnFilter(true, false);
      return;
    }
    const gap = 6;
    const edge = 8;
    const width = el.offsetWidth;
    let left = r.left;
    if (left + width > window.innerWidth - edge) left = r.right - width;      // a column on the right: right-aligned
    left = Math.max(edge, Math.min(left, window.innerWidth - width - edge));
    el.style.maxHeight = "";
    const natural = el.offsetHeight;
    const listNatural = pop.list.offsetHeight;
    const need = natural - listNatural + Math.min(listNatural, 96);           // the fixed parts and about 3 values
    const below = window.innerHeight - r.bottom - gap - edge;
    const above = r.top - gap - edge;
    let room;
    let top;
    if (natural <= below || (below >= above && below >= need)) {
      room = below;
      top = r.bottom + gap;
    } else if (above >= need) {
      room = above;
      top = r.top - gap - Math.min(natural, above);
    } else {
      room = window.innerHeight - 2 * edge;
      top = window.innerHeight - edge - Math.min(natural, room);
    }
    el.style.maxHeight = `${room}px`;
    el.style.left = `${Math.round(left)}px`;
    el.style.top = `${Math.round(top)}px`;
  }

  // ---------------------------------------------------------------- file numbers: assign each order line to a file

  /** The card above the order lines: the buyer's file numbers, the progress, and Assign / Remove for
      the lines selected in the table. */
  function assignPanel(view) {
    const ui = view.ui;
    ui.buyer = h("input", { type: "text", id: "buyer-input", className: "input buyer-input", autocomplete: "off",
      spellcheck: "false", maxlength: "100", placeholder: "Buyer name" });
    ui.reload = h("button", { type: "button", className: "btn", title: "Load the buyer's active file numbers again",
      onclick: () => reloadFileNumbers(view) }, "Reload");
    ui.buyer.addEventListener("keydown", (e) => {
      if (e.key === "Enter") { e.preventDefault(); reloadFileNumbers(view); }
    });
    ui.listStatus = h("div", { className: "assign-sub", "aria-live": "polite" });
    ui.barFill = h("span", { className: "bar-fill" });
    ui.bar = h("div", { className: "bar assign-bar", role: "progressbar", "aria-label": "Lines with a file number",
      "aria-valuemin": "0", "aria-valuemax": "100" }, ui.barFill);
    ui.progress = h("p", { className: "assign-progress-text" });
    ui.selection = h("p", { className: "assign-selection" });
    ui.assign = h("button", { type: "button", className: "btn btn-primary", disabled: true,
      onclick: () => startAssign(view) }, "Assign");
    ui.remove = h("button", { type: "button", className: "btn", disabled: true,
      onclick: () => assignSelected(view, null) }, "Remove file no");
    ui.clear = h("button", { type: "button", className: "btn btn-quiet", disabled: true, onclick: () => {
      setSelection(view, selectedIndexes(view), false);
      view.anchor = -1;
      updateAssignUi(view);
    } }, "Clear selection");
    ui.status = h("p", { className: "assign-status", role: "status" });
    ui.used = h("details", { className: "used", hidden: true });
    return h("section", { className: "card assign", "aria-labelledby": "assign-title" },
      h("div", { className: "assign-head" },
        h("div", { className: "assign-title" }, h("h2", { id: "assign-title" }, "File numbers"), ui.listStatus),
        h("div", { className: "buyer" }, h("label", { className: "buyer-label", for: "buyer-input" }, "Buyer"),
          ui.buyer, ui.reload)),
      h("div", { className: "assign-progress" }, ui.bar, ui.progress),
      h("div", { className: "assign-row" }, ui.selection,
        h("div", { className: "assign-actions" }, picker(view), ui.assign, ui.remove, ui.clear)),
      ui.status, ui.used);
  }

  // ---- loading the buyer's file numbers (GET /api/file-numbers; the server asks CIMS)

  function reloadFileNumbers(view) {
    const customer = String(view.report.customer || "");
    const buyer = view.ui.buyer.value.trim();
    // remembered for this visit: the next file of this customer asks for the same buyer
    if (buyer && buyer.toLowerCase() !== String(view.list.defaultBuyer || "").toLowerCase()) state.buyers.set(customer, buyer);
    else state.buyers.delete(customer);
    loadFileNumbers(view, buyer, true);
  }

  /** Load (or take from this visit's cache) the active file numbers for ``buyer`` ("" = the customer's buyer). */
  async function loadFileNumbers(view, buyer, force) {
    const list = view.list;
    const customer = String(view.report.customer || "");
    const key = `${customer}|${buyer.toLowerCase()}`;
    const ticket = ++list.ticket;              // a newer request makes this one's answer stale
    const cached = force ? null : state.fileLists.get(key);
    if (cached) {
      Object.assign(list, cached, { state: "ok", error: null });
      updateListUi(view);
      return;
    }
    Object.assign(list, { state: "loading", error: null });
    updateListUi(view);
    const params = new URLSearchParams();
    if (customer) params.set("customer", customer);
    if (buyer) params.set("buyer", buyer);
    let res = null;
    let timedOut = false;
    try {
      res = await getJson(`${API.fileNumbers}?${params}`, FILE_LIST_TIMEOUT_MS);
    } catch (e) {
      timedOut = Boolean(e && e.name === "AbortError");
    }
    if (state.view !== view || ticket !== list.ticket) return;
    const data = res && res.data;
    if (res && res.ok && isObject(data) && Array.isArray(data.file_numbers)) {
      const numbers = [...new Set(data.file_numbers.filter((n) => typeof n === "string" && n.trim()).map((n) => n.trim()))];
      const entry = { buyer: String(data.buyer || buyer), numbers, defaultBuyer: buyer ? list.defaultBuyer : String(data.buyer || "") };
      state.fileLists.set(key, entry);
      Object.assign(list, entry, { state: "ok", error: null });
    } else if (res && isObject(data) && isObject(data.error)) {
      const e = data.error;
      Object.assign(list, { state: "error", numbers: [], error: { code: String(e.code || "ERROR"),
        message: String(e.message || "The file numbers could not be loaded."), hint: e.hint ? String(e.hint) : "" } });
    } else {
      Object.assign(list, { state: "error", numbers: [], error: res
        ? { code: "UNEXPECTED_RESPONSE", message: `Unexpected response from the portal server (HTTP ${res.status}).`, hint: "Press Reload." }
        : { code: timedOut ? "TIMEOUT" : "NETWORK_ERROR",
          message: timedOut ? "The file numbers took too long to load." : "The portal server did not answer.",
          hint: "Check that the portal server is running, then press Reload." } });
    }
    updateListUi(view);
  }

  function updateListUi(view) {
    const { ui, list } = view;
    if (!ui.buyer) return;
    if (list.state === "ok" && document.activeElement !== ui.buyer) ui.buyer.value = list.buyer;
    ui.reload.disabled = list.state === "loading";
    ui.pick.disabled = list.state !== "ok";
    ui.listStatus.className = "assign-sub";
    if (list.state === "loading") {
      ui.listStatus.textContent = `Loading the active file numbers${ui.buyer.value.trim() ? ` of ${ui.buyer.value.trim()}` : ""}…`;
    } else if (list.state === "ok" && list.numbers.length) {
      ui.listStatus.textContent = `${plural(list.numbers.length, "active file number", "active file numbers")} of ${list.buyer}`;
    } else if (list.state === "ok") {
      ui.listStatus.classList.add("is-warn");
      ui.listStatus.textContent = `${list.buyer} has no active file number. Check the buyer name and press Reload.`;
    } else if (list.state === "error") {
      ui.listStatus.classList.add("is-error");
      ui.listStatus.replaceChildren(h("span", { className: "badge" }, list.error.code), " ",
        `The file numbers could not be loaded: ${list.error.message}`,
        list.error.hint ? h("span", { className: "assign-hint" }, list.error.hint) : ""); // ("" not null: replaceChildren writes "null")
    }
    view.picked = matchFileNo(view, ui.pick.value);
    if (!ui.options.hidden) renderOptions(view);
    updateAssignUi(view);
  }

  /** The file number in the list that is exactly this text (case and outer spaces ignored), else null. */
  function matchFileNo(view, text) {
    const wanted = String(text || "").trim().toLowerCase();
    if (!wanted || view.list.state !== "ok") return null;
    return view.list.numbers.find((n) => n.toLowerCase() === wanted) || null;
  }

  // ---- the file number picker: a combobox (type to search; ↑ ↓ Enter, or the mouse)

  function picker(view) {
    const ui = view.ui;
    ui.pick = h("input", { type: "text", id: "file-pick", className: "input pick-input", role: "combobox",
      "aria-autocomplete": "list", "aria-expanded": "false", "aria-controls": "file-options", "aria-label": "File number",
      placeholder: "Choose a file no…", autocomplete: "off", spellcheck: "false", disabled: true });
    ui.options = h("ul", { id: "file-options", className: "pick-list", role: "listbox", "aria-label": "File numbers", hidden: true });
    ui.pickActive = -1;
    ui.pickMatches = [];
    const open = () => {
      if (ui.pick.disabled) return;
      renderOptions(view);
      ui.options.hidden = false;
      ui.pick.setAttribute("aria-expanded", "true");
    };
    const close = () => {
      ui.options.hidden = true;
      ui.pick.setAttribute("aria-expanded", "false");
      ui.pick.removeAttribute("aria-activedescendant");
      ui.pickActive = -1;
    };
    const choose = (fileNo) => {
      view.picked = fileNo;
      ui.pick.value = fileNo;
      close();
      updateAssignUi(view);
    };
    ui.pick.addEventListener("input", () => {
      view.picked = matchFileNo(view, ui.pick.value);
      ui.pickActive = -1;
      open();
      updateAssignUi(view);
    });
    ui.pick.addEventListener("click", () => { if (ui.options.hidden) open(); });
    ui.pick.addEventListener("keydown", (e) => {
      if (e.key === "ArrowDown" || e.key === "ArrowUp") {
        e.preventDefault();
        if (ui.options.hidden) open();
        moveActive(view, e.key === "ArrowDown" ? 1 : -1);
      } else if (e.key === "Enter") {
        if (!ui.options.hidden) {
          const shown = ui.pickMatches.slice(0, MAX_PICK_OPTIONS);
          const fileNo = ui.pickActive >= 0 ? shown[ui.pickActive] : view.picked || (shown.length === 1 ? shown[0] : null);
          if (fileNo) { e.preventDefault(); choose(fileNo); }
        } else if (view.picked && view.selectedCount) {
          e.preventDefault();             // a second Enter assigns the chosen file number
          startAssign(view);
        }
      } else if (e.key === "Escape" && !ui.options.hidden) {
        e.preventDefault();
        e.stopPropagation();
        close();
      } else if (e.key === "Tab") {
        close();
      }
    });
    ui.pick.addEventListener("blur", () => {
      close();
      if (view.picked) ui.pick.value = view.picked;   // as the list writes it
    });
    ui.options.addEventListener("mousedown", (e) => e.preventDefault()); // keep the focus in the box
    ui.options.addEventListener("click", (e) => {
      const li = e.target.closest("li[data-no]");
      if (li) choose(li.dataset.no);
    });
    return h("div", { className: "pick" }, ui.pick, ui.options);
  }

  function renderOptions(view) {
    const ui = view.ui;
    const list = view.list;
    if (list.state !== "ok" || !list.numbers.length) {
      ui.pickMatches = [];
      ui.options.replaceChildren(h("li", { className: "pick-empty", role: "presentation" },
        list.state === "loading" ? "Loading the file numbers…" : "No file numbers to choose from."));
      return;
    }
    const typed = ui.pick.value.trim();
    const words = typed.toLowerCase().split(/\s+/).filter(Boolean);
    const matches = words.length && !view.picked
      ? list.numbers.filter((n) => { const low = n.toLowerCase(); return words.every((w) => low.includes(w)); })
      : list.numbers;                     // empty, or a whole number chosen: the full list to change it
    ui.pickMatches = matches;
    const shown = matches.slice(0, MAX_PICK_OPTIONS);
    if (ui.pickActive >= shown.length) ui.pickActive = shown.length - 1;
    const items = shown.map((fileNo, k) => {
      const used = view.usage.get(fileNo);
      return h("li", { id: `file-opt-${k}`, role: "option", className: "pick-option", "data-no": fileNo,
        "aria-selected": String(k === ui.pickActive), "data-current": fileNo === view.picked ? "true" : null },
      h("span", { className: "pick-no" }, fileNo),
      used ? h("span", { className: "pick-count" }, plural(used.lines, "line", "lines")) : null);
    });
    if (!shown.length) items.push(h("li", { className: "pick-empty", role: "presentation" }, `No file number contains “${typed}”.`));
    if (matches.length > shown.length) {
      items.push(h("li", { className: "pick-empty", role: "presentation" },
        `${nf.format(matches.length - shown.length)} more: type more of the number.`));
    }
    ui.options.replaceChildren(...items);
    const current = ui.options.querySelector('[data-current="true"]');
    if (current && ui.pickActive < 0) current.scrollIntoView({ block: "nearest" });
  }

  function moveActive(view, step) {
    const ui = view.ui;
    const count = Math.min(ui.pickMatches.length, MAX_PICK_OPTIONS);
    if (!count) return;
    ui.pickActive = ui.pickActive < 0 ? (step > 0 ? 0 : count - 1) : (ui.pickActive + step + count) % count;
    for (const li of ui.options.querySelectorAll('[aria-selected="true"]')) li.setAttribute("aria-selected", "false");
    const li = document.getElementById(`file-opt-${ui.pickActive}`);
    if (!li) return;
    li.setAttribute("aria-selected", "true");
    ui.pick.setAttribute("aria-activedescendant", li.id);
    li.scrollIntoView({ block: "nearest" });
  }

  // ---- selecting lines in the table

  function selectedIndexes(view) {
    const out = [];
    for (let i = 0; i < view.selected.length; i += 1) if (view.selected[i]) out.push(i);
    return out;
  }

  /** Select (on) or unselect lines; the rows on screen follow. */
  function setSelection(view, indexes, on) {
    const flag = on ? 1 : 0;
    for (const i of indexes) {
      if (view.selected[i] === flag) continue;
      view.selected[i] = flag;
      view.selectedCount += on ? 1 : -1;
      const tr = view.rowEls.get(i);
      if (tr) {
        tr.classList.toggle("is-selected", on);
        tr.firstChild.firstChild.checked = on;
      }
    }
  }

  /** A click on a row (or its box) selects or unselects it; Shift+click does every row from the last one clicked. */
  function onRowClick(view, e) {
    const tr = e.target.closest("tr");
    if (!tr || tr.parentNode !== view.tbody || tr.dataset.i == null) return;
    const box = tr.firstChild.firstChild;
    const onBox = e.target === box;
    if (!onBox) {
      const sel = window.getSelection();
      if (sel && !sel.isCollapsed && view.tbody.contains(sel.anchorNode)) return; // the user is selecting text
    }
    const index = Number(tr.dataset.i);
    const on = onBox ? box.checked : !view.selected[index];
    if (e.shiftKey && view.anchor >= 0 && view.anchor !== index) setSelection(view, rangeOfRows(view, view.anchor, index), on);
    else setSelection(view, [index], on);
    view.anchor = index;
    updateAssignUi(view);
  }

  /** The lines from a to b (both included), in the order the table shows them. */
  function rangeOfRows(view, a, b) {
    const list = view.matches;
    const pa = list ? list.indexOf(a) : a;
    const pb = list ? list.indexOf(b) : b;
    if (pa < 0 || pb < 0) return [b];
    const out = [];
    for (let p = Math.min(pa, pb); p <= Math.max(pa, pb); p += 1) out.push(list ? list[p] : p);
    return out;
  }

  /** The header box: select every line the filter shows (also the ones not on screen yet), or none of them. */
  function toggleAllShown(view) {
    const list = view.matches;
    const total = list ? list.length : view.orders.length;
    let inView = view.selectedCount;
    if (list) { inView = 0; for (const i of list) inView += view.selected[i]; }
    setSelection(view, list || view.orders.map((_, i) => i), inView < total);
    view.anchor = -1;
    updateAssignUi(view);
  }

  /** Selection summary, buttons, the header box and the Show counts. */
  function updateAssignUi(view) {
    const ui = view.ui;
    if (!ui.headBox) return;
    const list = view.matches;
    const total = list ? list.length : view.orders.length;
    let inView = view.selectedCount;
    if (list) { inView = 0; for (const i of list) inView += view.selected[i]; }
    ui.headBox.checked = total > 0 && inView === total;
    ui.headBox.indeterminate = inView > 0 && inView < total;
    ui.headBox.disabled = total === 0;
    const scope = list ? "shown by the filter" : "in the file";
    ui.headBox.title = inView === total && total ? `Unselect the ${plural(total, "line", "lines")} ${scope}`
      : `Select all ${plural(total, "line", "lines")} ${scope}`;
    ui.headBox.setAttribute("aria-label", ui.headBox.title);
    for (const span of ui.showSeg.querySelectorAll("span[data-label]")) {
      const value = span.previousSibling.value;
      const count = value === "all" ? view.orders.length : value === "done" ? view.assigned : view.orders.length - view.assigned;
      span.textContent = `${span.dataset.label} (${nf.format(count)})`;
    }
    if (!ui.assign) return;                     // no lines: no assign card
    const n = view.selectedCount;
    let units = 0;
    let withFile = 0;
    if (n) {
      for (let i = 0; i < view.selected.length; i += 1) {
        if (!view.selected[i]) continue;
        units += quantityOf(view.orders[i]);
        if (view.fileNo[i]) withFile += 1;
      }
      const hidden = n - inView;
      ui.selection.replaceChildren(h("strong", {}, `${plural(n, "line", "lines")} selected`), ` · ${plural(units, "unit", "units")}`,
        withFile ? ` · ${nf.format(withFile)} already with a file number` : "",
        hidden > 0 ? h("span", { className: "assign-hidden" }, ` · ${nf.format(hidden)} not shown by the filter`) : "");
    } else {
      ui.selection.textContent = "Select lines in the table: click a line, Shift+click for a range, or the box in the header for all lines shown.";
    }
    ui.assign.disabled = !(n && view.picked);
    ui.assign.textContent = n && view.picked ? `Assign to ${plural(n, "line", "lines")}` : "Assign";
    ui.assign.title = !view.picked ? "Choose a file number first" : !n ? "Select lines in the table first"
      : `Give the ${plural(n, "selected line", "selected lines")} the file number ${view.picked}`;
    ui.remove.disabled = !withFile;
    ui.clear.disabled = !n;
  }

  // ---- assigning

  /** Assign was pressed. Walmart: the pop-up asks for the days gap first. */
  function startAssign(view) {
    if (!view.picked || !view.selectedCount) return;
    if (view.daysGap) askDaysGap(view, view.picked);
    else assignSelected(view, view.picked);
  }

  /** Give the selected lines this file number (null: remove their file number). One step can be undone.
      Walmart: ``dates`` (in-store date -> delivery date) sets their delivery dates too. */
  function assignSelected(view, fileNo, dates) {
    const indexes = selectedIndexes(view);
    if (!indexes.length || (fileNo !== null && !fileNo)) return;
    const before = indexes.map((i) => view.fileNo[i]);
    const datesBefore = view.daysGap ? indexes.map((i) => deliveryOf(view, i)) : null;
    let moved = 0;
    let removed = 0;
    let units = 0;
    let undated = 0;
    for (const i of indexes) {
      const old = view.fileNo[i];
      if (old && fileNo && old !== fileNo) moved += 1;
      if (old && !fileNo) removed += 1;
      units += quantityOf(view.orders[i]);
      view.fileNo[i] = fileNo;
      if (view.daysGap) {
        setDelivery(view, i, (dates && isObject(view.orders[i]) && dates.get(view.orders[i].in_store_date)) || null);
        if (fileNo && !deliveryOf(view, i)) undated += 1;
      }
    }
    view.undo = { indexes, before, datesBefore };
    setSelection(view, indexes, false);
    view.anchor = -1;
    const given = [...new Set(dates ? dates.values() : [])].sort();
    const message = fileNo
      ? `${fileNo} given to ${plural(indexes.length, "line", "lines")} (${plural(units, "unit", "units")})`
        + `${moved ? `; ${nf.format(moved)} of them had another file number` : ""}`
        + `${given.length ? `; delivery ${given.length === 1 ? "date" : "dates"} ${given.join(", ")}` : ""}`
        + `${undated ? `; no delivery date for ${plural(undated, "line", "lines")} without an in-store date` : ""}.`
      : `File number${view.daysGap ? " and delivery date" : ""} removed from ${plural(removed, "line", "lines")}.`;
    changedFileNumbers(view, message, true);
  }

  function undoLast(view) {
    const undo = view.undo;
    if (!undo || state.view !== view) return;
    undo.indexes.forEach((i, k) => {
      view.fileNo[i] = undo.before[k];
      if (undo.datesBefore) setDelivery(view, i, undo.datesBefore[k]);
    });
    view.undo = null;
    setSelection(view, selectedIndexes(view), false);
    setSelection(view, undo.indexes, true);     // selected again, to give them another file number
    changedFileNumbers(view, `Undone: ${plural(undo.indexes.length, "line is", "lines are")} back as before, and selected.`, false);
  }

  // Walmart: the delivery date of a line (null = not set yet)
  const deliveryOf = (view, i) => (isObject(view.orders[i]) ? view.orders[i].delivery_date : null);
  const setDelivery = (view, i, date) => { if (isObject(view.orders[i])) view.orders[i].delivery_date = date; };

  /** After a change of the file numbers: counts, rows on screen, JSON, status line. */
  function changedFileNumbers(view, message, canUndo) {
    view.version += 1;
    if (view.daysGap) view.search = null;       // the filter also finds the delivery dates, which just changed
    updateProgress(view);
    // lines may leave or join what is shown: the switch, the filter box (it finds file numbers and Walmart's
    // delivery dates) and the File no (or Walmart's Delivery date) column filter look at what just changed
    if (view.show !== "all" || view.query || view.colFilters.has(FILE_COL.key)
        || (view.daysGap && view.colFilters.has("delivery_date"))) {
      applyFilter(view);
    } else {
      const dateCell = 1 + view.cols.findIndex((c) => c.key === "delivery_date");
      for (const [i, tr] of view.rowEls) {
        setFileCell(tr.lastChild, view.fileNo[i]);
        if (view.daysGap) setCell(tr.children[dateCell], deliveryOf(view, i));
      }
    }
    updateAssignUi(view);
    const ui = view.ui;
    ui.status.replaceChildren(message, canUndo
      ? h("button", { type: "button", className: "link-btn", onclick: () => undoLast(view) }, "Undo") : "");
  }

  /** The progress bar, the counts per file number and the list of file numbers in use. */
  function updateProgress(view) {
    const usage = new Map();
    let assigned = 0;
    view.fileNo.forEach((fileNo, i) => {
      if (!fileNo) return;
      assigned += 1;
      const entry = usage.get(fileNo) || { lines: 0, units: 0 };
      entry.lines += 1;
      entry.units += quantityOf(view.orders[i]);
      usage.set(fileNo, entry);
    });
    view.assigned = assigned;
    view.usage = usage;
    const ui = view.ui;
    if (!ui.bar) return;
    const total = view.orders.length;
    const done = total > 0 && assigned === total;
    ui.barFill.style.width = `${total ? (assigned / total) * 100 : 0}%`;
    ui.bar.setAttribute("aria-valuenow", String(total ? Math.floor((assigned / total) * 100) : 0));
    ui.bar.classList.toggle("is-done", done);
    ui.progress.classList.toggle("is-done", done);
    ui.progress.textContent = done
      ? `Every line has a file number (${plural(total, "line", "lines")}).`
      : `${nf.format(assigned)} of ${plural(total, "line", "lines")} ${total === 1 ? "has" : "have"} a file number`
        + ` · ${nf.format(total - assigned)} to go`;
    ui.used.hidden = !usage.size;
    const open = ui.used.open;
    ui.used.replaceChildren(h("summary", {}, `File numbers in use (${nf.format(usage.size)})`),
      h("ul", { className: "used-list" }, [...usage].map(([fileNo, u]) => h("li", {},
        h("button", { type: "button", className: "used-item", title: `Show the lines of ${fileNo}`,
          onclick: () => showFileLines(view, fileNo) },
        h("span", { className: "used-no" }, fileNo),
        h("span", { className: "used-count" }, `${plural(u.lines, "line", "lines")} · ${plural(u.units, "unit", "units")}`))))));
    ui.used.open = open;
  }

  /** Filter the table to the lines of one file number: the File no column filter; the other filters are cleared. */
  function showFileLines(view, fileNo) {
    closeColumnFilter(true, false);
    view.query = "";
    view.ui.filter.value = "";
    view.colFilters.clear();
    view.colFilters.set(FILE_COL.key, new Set([fileNo]));
    view.show = "all";
    for (const input of view.ui.showSeg.querySelectorAll("input")) input.checked = input.value === "all";
    applyFilter(view);
    view.wrap.focus();
  }

  /** Lines have a file number that was not copied or downloaded since the last change. */
  const hasUnsaved = (view) => Boolean(view && view.assigned > 0 && view.savedVersion !== view.version);

  /** May the result on screen be replaced? Asks first when file numbers would be lost. */
  function confirmDiscard() {
    const view = state.view;
    if (!hasUnsaved(view)) return true;
    return window.confirm(`${plural(view.assigned, "line has", "lines have")} a file number that was not copied or `
      + "downloaded yet (JSON tab). Discard these file numbers and continue?");
  }

  // ---------------------------------------------------------------- Walmart: the days gap pop-up

  /** Ask how many days before the in-store date the goods are delivered, one row per in-store date of the
      selected lines: in store (read only) | days gap | delivery date. OK assigns; Cancel and Escape change nothing. */
  function askDaysGap(view, fileNo) {
    const gaps = new Map();       // in-store date -> the days gap its lines have now (null: none, or not all the same)
    let undated = 0;
    for (const i of selectedIndexes(view)) {
      const inStore = isObject(view.orders[i]) ? view.orders[i].in_store_date : null;
      if (!isIsoDate(inStore)) { undated += 1; continue; }
      const delivery = deliveryOf(view, i);
      const gap = delivery ? daysBetween(delivery, inStore) : null;
      gaps.set(inStore, gaps.has(inStore) && gaps.get(inStore) !== gap ? null : gap);
    }
    const rows = [...gaps.keys()].sort().map((inStore) => gapRow(inStore, gaps.get(inStore) ?? view.daysGap));
    if (!rows.length) { assignSelected(view, fileNo, new Map()); return; }   // no in-store date to count from

    const dialog = h("dialog", { className: "gap-dialog", "aria-labelledby": "gap-title" },
      h("form", { method: "dialog" },
        h("h2", { id: "gap-title" }, `Assign ${fileNo} to ${plural(view.selectedCount, "line", "lines")}`),
        h("p", { className: "gap-note" }, "Delivery date = in-store date minus the days gap."),
        h("div", { className: "gap-rows" }, h("table", { className: "gap-table" },
          h("thead", {}, h("tr", {}, ["In store", "Days gap", "Delivery date"].map((t) => h("th", { scope: "col" }, t)))),
          h("tbody", {}, rows.map((row) => row.el)))),
        undated ? h("p", { className: "gap-note is-warn" },
          `${plural(undated, "selected line has", "selected lines have")} no in-store date, so no delivery date.`) : null,
        h("div", { className: "gap-actions" },
          h("button", { type: "button", className: "btn gap-cancel", onclick: () => dialog.close() }, "Cancel"),
          h("button", { type: "submit", className: "btn btn-primary gap-ok", value: "ok" }, "OK"))));
    // the Enter that opened the pop-up, still held down, must not press OK
    dialog.addEventListener("keydown", (e) => { if (e.key === "Enter" && e.repeat) e.preventDefault(); });
    dialog.addEventListener("close", () => {
      dialog.remove();
      if (dialog.returnValue !== "ok" || state.view !== view) return;
      assignSelected(view, fileNo, new Map(rows.map((row) => [row.inStore, row.delivery])));
    });
    document.body.append(dialog);
    dialog.showModal();
    rows[0].days.focus();
    rows[0].days.select();
  }

  /** One row of the pop-up. The days box decides (type, ▲ ▼, arrow keys or mouse wheel); a date chosen in the
      calendar sets the days. */
  function gapRow(inStore, start) {
    const days = h("input", { type: "number", className: "input gap-days", min: "0", max: MAX_DAYS_GAP, step: "1",
      required: true, value: start, "aria-label": `Days gap for in-store date ${inStore}` });
    const date = h("button", { type: "button", className: "input gap-date", title: "Choose the date in a calendar" });
    const calendar = h("input", { type: "date", className: "gap-calendar", tabindex: "-1", "aria-hidden": "true",
      min: daysBefore(inStore, MAX_DAYS_GAP), max: inStore });
    const row = { inStore, days, delivery: null, el: null };

    const show = () => {
      row.delivery = days.validity.valid ? daysBefore(inStore, days.valueAsNumber) : null;
      date.textContent = row.delivery || "—";
      date.setAttribute("aria-label", `Delivery date ${row.delivery || "not set"}, for in-store date ${inStore}: choose in a calendar`);
      calendar.value = row.delivery || "";
    };
    const step = (by) => {
      const now = Number.isFinite(days.valueAsNumber) ? Math.round(days.valueAsNumber) : start;
      days.value = String(Math.max(0, Math.min(MAX_DAYS_GAP, now + by)));
      show();
    };
    days.addEventListener("input", show);
    let turned = 0;
    days.addEventListener("wheel", (e) => {
      if (document.activeElement !== days) return;
      e.preventDefault();
      turned += e.deltaMode ? e.deltaY * 40 : e.deltaY;      // a touchpad sends many small steps
      if (Math.abs(turned) >= 40) { step(turned < 0 ? 1 : -1); turned = 0; }
    }, { passive: false });
    date.addEventListener("click", () => { try { calendar.showPicker(); } catch (e) { calendar.focus(); } });
    calendar.addEventListener("input", () => {
      if (calendar.value) days.value = String(daysBetween(calendar.value, inStore));
      show();                                                // after "Clear" the date comes back
    });

    /** ▲ or ▼: one day per click; held down it goes on. */
    const arrow = (sign, label, by) => {
      const button = h("button", { type: "button", className: "gap-arrow", tabindex: "-1", "aria-label": label, title: label }, sign);
      let timer = 0;
      const stop = () => clearTimeout(timer);
      const again = (wait) => { timer = setTimeout(() => { if (button.isConnected) { step(by); again(60); } }, wait); };
      button.addEventListener("mousedown", (e) => {
        if (e.button !== 0) return;
        e.preventDefault();
        days.focus();
        stop();
        step(by);
        again(400);
      });
      button.addEventListener("mouseup", stop);
      button.addEventListener("mouseleave", stop);
      button.addEventListener("click", (e) => { if (!e.detail) step(by); });   // pressed without a mouse
      return button;
    };
    row.el = h("tr", { className: "gap-row", "data-in-store": inStore },
      h("td", {}, h("span", { className: "input gap-in-store" }, inStore)),
      h("td", {}, h("span", { className: "gap-step" },
        h("span", { className: "gap-arrows" }, arrow("▲", "One day more", 1), arrow("▼", "One day less", -1)), days)),
      h("td", {}, h("span", { className: "gap-pick" }, date, calendar)));
    show();
    return row;
  }

  // ---------------------------------------------------------------- JSON view

  function jsonView(view) {
    view.pre = h("pre", { className: "json", tabindex: "0", "aria-label": "Response JSON" });
    view.size = h("span", { className: "muted json-size" });
    view.jsonNote = h("p", { className: "note json-note", hidden: true });
    const status = h("span", { className: "copy-status", role: "status" });
    return [
      h("div", { className: "json-tools" },
        h("button", { type: "button", className: "btn", onclick: () => copyJson(view, status) }, "Copy JSON"),
        h("button", { type: "button", className: "btn", onclick: () => downloadJson(view) }, "Download JSON"),
        status, view.size),
      view.jsonNote,
      view.pre,
    ];
  }

  /** The report with each order line's file number ("file_no", null when not assigned yet): what the
      JSON tab, Copy and Download give. The server's report is kept as it came. */
  function exportReport(view) {
    const orders = view.orders.map((o, i) => (isObject(o) ? { ...o, file_no: view.fileNo[i] } : o));
    const report = { ...view.report, orders };
    return view.daysGap ? withDeliveryDates(report) : report;
  }

  /** Walmart: wherever the report has a delivery date it is the one worked out on this page, with the in-store
      date of the file below it: in the lines (already), in totals and in the units per source. */
  function withDeliveryDates(report) {
    const lines = report.orders.filter(isObject);
    const out = { ...report };
    if (isObject(report.totals)) {
      out.totals = Object.fromEntries(Object.entries(report.totals).flatMap(([key, value]) => (key === "delivery_dates"
        ? [[key, new Set(lines.map((o) => o.delivery_date).filter(Boolean)).size], ["in_store_dates", value]]
        : [[key, value]])));
    }
    if (Array.isArray(report.sources)) {
      out.sources = report.sources.map((source) => {
        if (!isObject(source) || !Array.isArray(source.delivery_dates)) return source;
        const dates = new Map();
        for (const o of lines) {
          if (o.source !== source.source) continue;
          const key = `${o.in_store_date}|${o.delivery_date}`;
          const entry = dates.get(key) || { delivery_date: o.delivery_date, in_store_date: o.in_store_date, quantity: 0 };
          entry.quantity += quantityOf(o);
          dates.set(key, entry);
        }
        return { ...source, delivery_dates: [...dates.values()] };
      });
    }
    return out;
  }

  function jsonText(view) {
    if (view.jsonVersion !== view.version) {
      view.jsonText = JSON.stringify(exportReport(view), null, 2);
      view.jsonVersion = view.version;
    }
    return view.jsonText;
  }

  /** Fill the <pre> when the JSON tab is opened (again after the file numbers changed), in blocks of
      lines (see .json-chunk). */
  function fillJson(view) {
    if (view.shownVersion === view.version) return;
    view.shownVersion = view.version;
    view.pre.replaceChildren();
    const text = jsonText(view);
    view.size.textContent = fmtBytes(new Blob([text]).size);
    const missing = view.orders.length - view.assigned;
    const what = view.daysGap ? 'no file number and no delivery date yet ("file_no" and "delivery_date": null)'
      : 'no file number yet ("file_no": null)';
    view.jsonNote.textContent = missing
      ? `${plural(missing, "line has", "lines have")} ${what}. Assign them in the Order lines tab.` : "";
    view.jsonNote.hidden = !missing;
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
    const version = view.version;
    const ok = await copyText(jsonText(view));
    if (ok) view.savedVersion = version;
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
    view.savedVersion = view.version;
    const url = URL.createObjectURL(new Blob([jsonText(view)], { type: "application/json" }));
    const files = isObject(view.report.files) ? view.report.files : {};
    const link = h("a", { href: url, download: downloadName(files.raw_material || view.report.file), hidden: true });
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
      if (state.files.length && !state.busy && !confirmDiscard()) {
        // cancelled: the customer of the result on screen stays chosen
        for (const input of els.customerOptions.querySelectorAll("input")) input.checked = input.value === state.customer;
        return;
      }
      updateCustomerInfo();
      if (state.files.length && !state.busy) run();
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
    els.runAgain.addEventListener("click", () => { if (confirmDiscard()) run(); });
    els.cancel.addEventListener("click", () => { if (state.xhr) state.xhr.abort(); });
    // Closing or reloading the page would lose file numbers that were not copied or downloaded.
    window.addEventListener("beforeunload", (e) => {
      if (hasUnsaved(state.view)) { e.preventDefault(); e.returnValue = ""; }
    });

    // A file dropped anywhere on the page is taken; the browser never opens it itself.
    const hasFiles = (e) => Boolean(e.dataTransfer) && Array.from(e.dataTransfer.types || []).includes("Files");
    let dragTimer = 0;
    window.addEventListener("dragover", (e) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
      const closed = state.busy || popupOpen();
      e.dataTransfer.dropEffect = closed ? "none" : "copy";
      document.body.classList.toggle("dragging", !closed);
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

    // A column filter pop-up closes, keeping the filter, on a click outside it, and that click then does what it
    // does (a funnel, a chip, Clear all, a tab…), except on a line of the table: there it only closes the pop-up
    // and does not select the line. It closes on the click, not on the press: closing can redraw the table and the
    // chips and move the columns, and a press whose target is redrawn or moved before the release gives no click.
    const outside = (pop, target) => !pop.el.contains(target) && !pop.button.contains(target);
    document.addEventListener("mousedown", (e) => {
      const pop = state.colf;
      if (!pop) return;
      pop.pressed = outside(pop, e.target);
      if (pop.pressed && e.button !== 0) closeColumnFilter(true, false);     // a right or middle press: no click comes
    }, true);
    document.addEventListener("mouseup", () => {
      const pop = state.colf;
      // released far from where it was pressed, no click may come: close all the same, once any click is done
      if (pop && pop.pressed) setTimeout(() => { if (state.colf === pop) closeColumnFilter(true, false); }, 0);
    }, true);
    document.addEventListener("click", (e) => {
      const pop = state.colf;
      if (!pop || !outside(pop, e.target)) return;
      const onLines = Boolean(pop.view.tbody && pop.view.tbody.contains(e.target));
      closeColumnFilter(true, false);
      if (onLines) { e.stopPropagation(); e.preventDefault(); }
    }, true);

    loadCustomers();
    refreshHealth();
  }

  init();
})();
