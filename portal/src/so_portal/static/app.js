/* SO Portal page: upload a customer order Excel file, show the order lines, assign each line to one of
   the buyer's file numbers, and give the JSON (with file_no on every line). Walmart only: its file has
   in-store dates; "Calculate delivery date" (or Assign, for lines still without one) opens a pop-up that asks for
   the days gap that gives the delivery dates.
   Every column of the order lines has a filter (Excel's way: type to search its values, tick the ones to show).
   Quince only: its file has no sizes; a card asks for each style's size ratio (%), and Calculate reads the file again
   with it (the server splits the units into sizes).
   Dockers only: its orders come by account; a line under the customers lists them (Liverpool now, the rest are coming).
   Kiabi only: its file is the order of one style, but does not have the style number; the user types it with the upload
   (when the file name has it, the box is filled from there).
   Next only: each line also has the Type (Online / Retail), the Delivery no. and the Item / Option code; the facts
   show the booking ref of the report, and "Totals" (its deliveries' Totals added up) when they differ from the units.
   Kontoor only: its order comes in two steps. The master file (the user chooses its month tab) has no sizes and is sent
   first; each PO file that comes later fills in the sizes on top of the version sent last, and is sent as the next
   version. A card says how many styles have sizes, asks for the colours that are typed by hand, and lists what differs
   from the master and the POs that were not used.
   Send to Epicoms: the card "Epicoms" says which version of the order this upload is (an order sent before comes again
   as version 2, 3, ...) and sends it; the tab "Changes" lists what differs from the version sent last.
   Plain JavaScript, no build step, no external requests. Server and file data never go into
   innerHTML: the DOM is built with createElement / textContent only. */
"use strict";

(() => {
  // ---------------------------------------------------------------- settings

  const API = { health: "/api/health", customers: "/api/customers", extract: "/api/extract",
    fileNumbers: "/api/file-numbers", epicomsCheck: "/api/epicoms/check", epicomsSend: "/api/epicoms/send",
    kontoorExceptions: "/api/kontoor/exceptions" };
  const PAGE_ROWS = 1000;                  // table rows added per "Show more"
  const PREVIEW_ROWS = 100;                // rows drawn while a column filter pop-up is open (each tick redraws them)
  const MAX_PROBLEMS = 200;                // items listed per problem group
  const COLOUR_LIMIT = 400 * 1024;         // colour the JSON only below this size
  const JSON_CHUNK_LINES = 400;            // JSON lines per block (matches .json-chunk in style.css)
  const UPLOAD_TIMEOUT_MS = 10 * 60 * 1000;
  const FETCH_TIMEOUT_MS = 8000;
  const FILE_LIST_TIMEOUT_MS = 30000;      // the server waits up to 20 s for the CIMS file list service
  const EPICOMS_TIMEOUT_MS = 60000;        // Epicoms: the check (version, changes) and Send to Epicoms
  const MAX_PICK_OPTIONS = 500;            // file numbers listed at once in the picker (type to narrow)
  const MAX_FILTER_VALUES = 500;           // values listed at once in a column filter (type to narrow)
  const BLANK = "\u0000";                  // a column filter's key for an empty cell, listed as "(Blanks)"
  const MB = 1024 * 1024;
  const DAY_MS = 24 * 60 * 60 * 1000;
  // Customers whose file gives the in-store date, not the delivery date: delivery date = in-store date minus the
  // days gap. The pop-up on Assign starts with this many days.
  const DAYS_GAP = { __proto__: null, walmart: 80 };
  const MAX_DAYS_GAP = 365;
  // Customers whose file has no sizes (Quince) list the sizes of their size ratio (GET /api/customers: ratio_sizes).
  // A style's percentages must add up to 100 ± this, as the server checks (figures rounded in a mail).
  const RATIO_TOLERANCE = 0.5;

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
    { id: "quince", name: "Quince", file: "Forecast file (sheet 'Detail')", file2: "",
      extensions: [".xlsx", ".xlsm", ".xls"], ratioSizes: ["XS", "S", "M", "L", "XL", "XXL", "XXXL"] },
    { id: "dockers", name: "Dockers", file: "Liverpool Order Commit file (sheet 'EPIC')", file2: "",
      extensions: [".xlsx", ".xlsm", ".xls"], accounts: [{ id: "liverpool", name: "Liverpool" }],
      accountsComing: ["IAC", "RETRO", "ORBICO", "KARMA", "BR", "MODALUX"] },
    { id: "kiabi", name: "Kiabi", file: "Order Commit file (one style per file)", file2: "",
      extensions: [".xlsx", ".xlsm", ".xls"], needsStyle: true },
    { id: "next", name: "Next", file: "Contract Confirmation Report", file2: "",
      extensions: [".xlsx", ".xlsm", ".xls"] },
    { id: "academy", name: "Academy", file: "Order Commit file (sheet 'Complex Pack Item Details')", file2: "",
      extensions: [".xlsx", ".xlsm", ".xls"] },
    { id: "kontoor", name: "Kontoor", file: "Master file (choose its month tab), then the PO files with the sizes", file2: "",
      extensions: [".xlsx", ".xlsm", ".xls"], twoSteps: true },
  ];
  // The errors that say that the file chosen is not the right one (the others: it can be read later)
  const WRONG_FILE = new Set(["NOT_EXCEL", "ENCRYPTED_FILE", "UNSUPPORTED_FORMAT", "EMPTY_FILE", "FILE_TOO_LARGE",
    "FILE_NOT_READABLE", "WRONG_CUSTOMER", "INVALID_FILE"]);
  // __proto__: null, so a key from the data such as "constructor" finds nothing.
  const TOTAL_LABELS = {
    __proto__: null, lines: "Order lines", quantity: "Units", styles: "Styles", delivery_dates: "Delivery dates",
    pos: "POs", undated_quantity: "Units without date", order_plans: "Order plans", file_quantity: "Units in the file",
    confirmed_quantity: "Supplier confirmed",
  };
  const FILE_LABELS = { __proto__: null, raw_material: "Raw material file", finished_goods: "Finished goods file" };
  const SOURCE_LABELS = { __proto__: null, STORE_IS: "Store IS", STORE_REPL: "Store REPL", ONLINE_REPL: "Online REPL" };
  // the File no column: its values are the page's file numbers (view.fileNo), not a field of the order line
  const FILE_COL = { key: "file_no", label: "File no", file: true };
  const ICONS = { pass: "✓", warn: "!", error: "×", neutral: "–" };
  const nf = new Intl.NumberFormat("en-US");
  const pctf = new Intl.NumberFormat("en-US", { maximumFractionDigits: 2 });   // a percentage: 100, 99.9, 32.25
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
    accountRow: $("account-row"), accountOptions: $("account-options"), accountComing: $("account-coming"),
    styleRow: $("style-row"), styleInput: $("style-input"), styleRead: $("style-read"), styleHint: $("style-hint"),
    tabSet: $("tab-set"), tabOptions: $("tab-options"), tabHint: $("tab-hint"),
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
    busySince: 0,        // when the reading started (performance.now())
    focusBack: null,     // element to give the focus back to after a run
    view: null,          // the report on screen (table, file numbers and JSON state)
    customer: "",        // the customer of the last run: a cancelled customer change goes back to it
    account: "",         // the account of the last run (Dockers): a cancelled account change goes back to it
    accounts: new Map(), // per customer: the account the user chose
    styleTyped: false,   // Kiabi: a style no. was typed that the lines on screen do not have
    styleForFile: false, // …and it is for the file chosen now (it is still to be read), not for the next one
    // Kontoor: the month tabs of the file with this key (fileKey), and the one chosen ("" = not yet)
    tab: { key: "", list: [], chosen: "" },
    fileLists: new Map(), // file numbers loaded in this visit, per "customer|buyer" (Reload asks again)
    buyers: new Map(),   // per customer: the buyer name the user asked for (when not the default one)
    colf: null,          // the column filter pop-up that is open (one at a time)
    // Quince: the size ratio typed on the page (see ratioToUpload): {key (the file), values: style -> Map(size -> text
    // typed), all: size -> the text of an "All styles" box, applied: the ratio sent with the file (after Calculate) or
    // null, undo: the ratio applied before a Calculate that has no answer yet, carried: typed for another file}
    ratio: null,
    calculating: null,   // Calculate was pressed: {top: where its button was in the window}, for the run it starts
    afterRatio: null,    // …the same for that run ({top, run}): the card stays in place when the lines come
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

  /* The customers by division, in the order shown (Uniqlo first in Div 2). A customer not named here (a new one
     from the server) goes at the end of Div 2. */
  const DIVISIONS = [
    { name: "Div 1", tone: "d1", ids: ["walmart"] },
    { name: "Div 2", tone: "d2", ids: ["uniqlo", "amazon", "quince", "dockers", "academy", "kontoor"], rest: true },
    { name: "Div 3", tone: "d3", ids: ["dunnes", "kiabi", "next"] },
  ];

  function renderCustomers() {
    const current = selectedCustomer();
    const options = state.customers;
    const selected = options.some((c) => c.id === current) ? current : "";
    const named = new Set(DIVISIONS.flatMap((d) => d.ids));
    const groups = DIVISIONS.map((d) => {
      let list = d.ids.map((id) => options.find((c) => c.id === id)).filter(Boolean);
      if (d.rest) list = [...list, ...options.filter((c) => !named.has(c.id))];
      return list.length ? h("div", { className: `div-group ${d.tone}`, role: "group", "aria-label": d.name },
        h("div", { className: "div-head" }, h("span", { className: "div-tag", text: d.name })),
        h("div", { className: "cust-list" }, list.map((c) => h("label", { className: "cust", title: c.name },
          h("input", { type: "radio", name: "customer", value: c.id, checked: c.id === selected }),
          h("span", { className: "cust-face" },
            h("span", { className: "cust-mono", "aria-hidden": "true", text: c.name.charAt(0).toUpperCase() }),
            h("span", { className: "cust-name", text: c.name })))))) : null;
    }).filter(Boolean);
    els.customerOptions.replaceChildren(...groups);
    updateCustomerInfo();
  }

  /** The account the user chose ("" when there is none, or the account row is hidden). */
  const selectedAccount = () => (els.accountRow.hidden ? ""
    : (els.accountOptions.querySelector("input:checked") || { value: "" }).value);

  /** Dockers: the account options of the chosen customer, and the accounts that are coming (a very small line). */
  function renderAccounts() {
    const customer = customerById(selectedCustomer());
    const accounts = customer && Array.isArray(customer.accounts) ? customer.accounts : [];
    if (!customer || !accounts.length) {
      els.accountRow.hidden = true;
      els.accountOptions.replaceChildren();
      els.accountComing.textContent = "";
      return;
    }
    const remembered = state.accounts.get(customer.id);
    const chosen = accounts.some((a) => a.id === remembered) ? remembered : accounts.length === 1 ? accounts[0].id : "";
    const inputs = Array.from(els.accountOptions.querySelectorAll("input"));
    const same = inputs.length === accounts.length && inputs.every((input, k) => input.value === accounts[k].id
      && input.nextElementSibling && input.nextElementSibling.textContent === accounts[k].name);
    if (same) {
      for (const input of inputs) input.checked = input.value === chosen;
    } else {
      els.accountOptions.replaceChildren(...accounts.map((a) => h("label", { className: "seg-option" },
        h("input", { type: "radio", name: "account", value: a.id, checked: a.id === chosen }),
        h("span", { text: a.name }))));
    }
    const coming = Array.isArray(customer.accountsComing) ? customer.accountsComing : [];
    els.accountComing.textContent = coming.length ? `${coming.join(", ")} ${coming.length === 1 ? "is" : "are"} coming` : "";
    els.accountComing.hidden = !coming.length;
    els.accountRow.hidden = false;
  }

  function updateCustomerInfo() {
    const id = selectedCustomer();
    const customer = customerById(id);
    renderAccounts();
    updateStyleUi();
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

  // ---- Kiabi: the style number. A file is the order of one style, but the number is not in it, so the user types it
  // here. Left empty, the server takes it from the file name when that has one (FKS27SDBROD@EA1601.xlsx: what comes after
  // the @ is left out) and the box then shows it; a name without one: STYLE_MISSING, and the page asks for it. A style is
  // for one file: the next file never gets the style of the lines on screen, nor one typed for a file that was not read
  // in the end (state.styleForFile). It gets a style typed before it is chosen, also when a wrong file came in between.

  const needsStyle = (id) => { const c = customerById(id); return Boolean(c && c.needsStyle); };
  const styleText = () => els.styleInput.value.split("@")[0].trim().toUpperCase();     // as the server reads it
  /** The style of the lines on screen ("" when there are none, or for another customer). */
  const styleShown = () => (state.view && needsStyle(state.view.report.customer) ? String(state.view.report.style || "") : "");
  /** The style typed that the lines on screen do not have ("" when there is none): Enter or Read file reads it. */
  const styleWaiting = () => (styleText() === styleShown() ? "" : styleText());

  /** The style box, its hint and Read file (there when a file waits to be read with the style typed). */
  function updateStyleUi() {
    els.styleRow.hidden = !needsStyle(selectedCustomer());
    const shown = styleShown();
    const waiting = state.files.length ? styleWaiting() : "";
    const hint = state.busy ? "Reading the file…" : !state.files.length ? "The file has no style number, so type it here. When the file name has it (FKS27SDBROD@EA1601), "
        + "you can leave this empty."
      : waiting ? (shown ? `The lines below are style ${shown}. Press Enter or Read file to read the file as ${waiting}.`
        : "Press Enter or Read file to read the file with this style no.")
        : !shown ? "The file has no style number: type it here, then press Enter."
          : state.view.report.style_in_file_name === shown ? "Taken from the file name. If it is not right, type the style no. here."
            : "Every order line below has this style no.";
    if (els.styleHint.textContent !== hint) els.styleHint.textContent = hint;
    if (state.busy) return;                                     // (Read file stays as it is until the answer)
    if (!waiting && document.activeElement === els.styleRead) els.styleInput.focus();      // (a hidden button loses the focus)
    els.styleRead.hidden = !waiting;
  }

  /** Enter in the style box, or Read file: read the chosen file with the style typed. */
  function readWithStyle() {
    if (state.busy || popupOpen()) return;
    if (!state.files.length) els.drop.focus();                  // no file yet: that is the next step
    else if (styleShown() && !styleWaiting()) keepStyleShown(); // nothing new to read
    else if (confirmDiscard()) run();
  }

  function clearStyle() {
    els.styleInput.value = "";
    state.styleTyped = false;
    state.styleForFile = false;
  }

  /** An emptied box, or one with the same style and its @ part, goes back to the style of the lines on screen. */
  function keepStyleShown() {
    if (!styleShown() || styleWaiting()) return;
    els.styleInput.value = styleShown();
    updateStyleUi();
  }

  /** The server found no style number: neither typed, nor in the file name. */
  function askStyle() {
    const file = state.files[0];
    setBanner("warn", "Type the style no.", `'${file ? file.name : "The file"}' is ready, but Kiabi files do not have the style `
      + "number in them, and this file name does not have it either. Type it above and press Enter.");
    state.styleForFile = true;
    updateStyleUi();
    els.styleInput.focus();
  }

  // ---- Kontoor: the month tab. A master file has a tab per month, and each is a sales order of its own. The server
  // names them (TAB_MISSING); they are shown under the file, and a click reads the file with that tab. They stay there to
  // choose another month, until another file is chosen.

  const twoSteps = (id) => { const c = customerById(id); return Boolean(c && c.twoSteps); };
  /** The month tab to send with this file ("" = none: not chosen yet, a PO file, or another customer). */
  const tabToUpload = (customer, file) => (twoSteps(customer) && state.tab.key === fileKey(file) ? state.tab.chosen : "");

  function updateTabUi() {
    const file = state.files[0];
    const shown = Boolean(file && twoSteps(selectedCustomer()) && state.tab.list.length > 1 && state.tab.key === fileKey(file));
    els.tabSet.hidden = !shown;
    if (!shown) return;
    for (const input of els.tabOptions.querySelectorAll("input")) input.checked = input.value === state.tab.chosen;
    els.tabHint.textContent = state.tab.chosen ? "Each month is a sales order of its own. Click another month to read that one."
      : "Each month is a sales order of its own. Click one and it is read at once.";
  }

  /** The master file has several month tabs and none was chosen: ask. */
  function askTab(tabs) {
    const file = state.files[0];
    const list = tabs.filter((t) => isObject(t) && typeof t.name === "string" && t.name);
    state.tab = { key: file ? fileKey(file) : "", list, chosen: "" };
    els.tabOptions.replaceChildren(...list.map((t) => h("label", { className: "seg-option", title: t.title || null },
      h("input", { type: "radio", name: "month-tab", value: t.name }),
      h("span", {}, h("strong", {}, t.name), h("small", {}, `${plural(Number(t.styles) || 0, "style", "styles")} · `
        + `${nf.format(Number(t.quantity) || 0)} pcs`)))));
    updateTabUi();
    setBanner("warn", "Choose the month", `'${file ? file.name : "The file"}' has ${nf.format(list.length)} month tabs, and each `
      + "is a sales order of its own. Click the month above and it is read at once.");
    const first = els.tabOptions.querySelector("input");
    if (first) first.focus();
  }

  function normaliseCustomers(data) {
    if (!isObject(data) || !Array.isArray(data.customers)) return null;
    const list = data.customers.filter((c) => isObject(c) && typeof c.id === "string" && c.id && c.id !== "auto")
      .map((c) => ({ id: c.id, name: String(c.name || c.id), file: String(c.file || ""), file2: String(c.file2 || ""),
        extensions: Array.isArray(c.extensions) ? c.extensions.map((e) => String(e).toLowerCase()) : [],
        ratioSizes: Array.isArray(c.ratio_sizes) ? c.ratio_sizes.filter((z) => typeof z === "string" && z.trim()) : [],
        accounts: Array.isArray(c.accounts) ? c.accounts.filter((a) => isObject(a) && typeof a.id === "string" && a.id)
          .map((a) => ({ id: a.id, name: String(a.name || a.id) })) : [],
        accountsComing: Array.isArray(c.accounts_coming)
          ? c.accounts_coming.filter((z) => typeof z === "string" && z.trim()) : [],
        needsStyle: c.needs_style === true, twoSteps: c.two_steps === true }));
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
    const sameAgain = state.files.length > 0 && sameFile(state.files[0], files[0]);
    // keep the file numbers assigned on screen, and (Kontoor) the sizes that were not sent yet
    if (!(sameAgain ? confirmDiscard() : confirmNextFile())) return;
    let list = files.slice(0, 2);
    // A two-file customer (Uniqlo): a single file is added to the one already chosen.
    if (needsTwo(selectedCustomer()) && files.length === 1 && state.files.length === 1 && !isFolder
        && !state.fileIsFolder && !sameFile(state.files[0], files[0])) {
      list = [state.files[0], files[0]];
    }
    state.files = list;
    state.dropped = Math.max(files.length, list.length);
    state.fileIsFolder = Boolean(isFolder);
    if (!sameAgain && (!state.styleTyped || state.styleForFile)) clearStyle();     // (that was the style of the file before)
    els.upload.classList.add("has-file");
    els.fileRow.hidden = false;
    showFiles();
    run();
  }

  /** The chosen file(s) in the file row, with a note when more files were chosen than the customer uses. */
  function showFiles() {
    updateTabUi();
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
    // Calculate (Quince): the result stays on screen, greyed out and inert, until the new one comes, so the page does
    // not jump and the second click of a double-click does not land on whatever would move under the pointer
    const calc = state.calculating;
    state.calculating = null;
    state.afterRatio = calc && customer ? { top: calc.top, run: runId } : null;
    if (state.afterRatio) holdResult();
    else clearResult();
    if (!customer) {
      const names = files.map((f) => `'${f.name}'`).join(" and ");
      setBanner("warn", "Choose the customer", files.length > 1
        ? `${names} are ready. Click the customer above and they are read at once.`
        : `${names} is ready. Click the customer above and it is read at once.`);
      return;
    }
    const chosenCustomer = customerById(customer);
    const account = selectedAccount();
    state.account = account;
    if (chosenCustomer && chosenCustomer.accounts && chosenCustomer.accounts.length && !account) {
      setBanner("warn", "Choose the account", `Choose the ${chosenCustomer.name} account above and the file is read at once.`);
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
    else {
      upload(send, customer, runId, ratioToUpload(customer, send), account, needsStyle(customer) ? styleText() : "",
        tabToUpload(customer, send[0]));
    }
  }

  /** POST the file(s): 'file', and 'file2' for a two-file customer (Uniqlo; the server tells them apart); Quince: the
      size ratio in 'size_ratio' once it was calculated; Kiabi: the style no. in 'style', when there is one in its box;
      Kontoor: the month tab in 'tab', once it was chosen. */
  function upload(files, customer, runId, ratio, account, style, tab) {
    const form = new FormData();
    form.append("customer", customer);
    form.append("file", files[0], files[0].name);
    if (files[1]) form.append("file2", files[1], files[1].name);
    if (ratio) form.append("size_ratio", JSON.stringify(ratio));
    if (account) form.append("account", account);
    if (style) form.append("style", style);
    if (tab) form.append("tab", tab);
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
    els.tabSet.disabled = on;
    els.styleInput.disabled = on;
    els.styleRead.disabled = on;
    els.runAgain.disabled = on;
    els.drop.setAttribute("aria-disabled", String(on));
    els.cancel.hidden = !on;
    els.busy.hidden = !on;
    els.resultArea.setAttribute("aria-busy", String(on));
    if (on) {
      state.busySince = performance.now();
      showUploadProgress(0);
      updateStyleUi();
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
      if (e.code === "STYLE_MISSING") { askStyle(); return; }      // (Kiabi) nothing is wrong: the page asks for it
      if (e.code === "TAB_MISSING" && Array.isArray(body.tabs)) { askTab(body.tabs); return; }        // (Kontoor) the same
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
    releaseResult();
    els.banner.className = "banner";
    els.banner.replaceChildren();
    els.result.replaceChildren();
  }

  /** Keep the result on screen while it is made again (Calculate), greyed out and not usable. */
  function holdResult() {
    closeColumnFilter(true, false);
    state.view = null;                 // (handlers of the old view stop: they check state.view)
    els.result.inert = true;
    els.result.classList.add("is-held");
  }

  function releaseResult() {
    els.result.inert = false;
    els.result.classList.remove("is-held");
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
    undoCalculate(null);
    state.styleForFile = true;
    updateStyleUi();
    setBanner("neutral", "Cancelled.", "Press Run again to read the file again, or choose another file.");
  }

  function showError(error) {
    clearResult();
    undoCalculate(error);
    state.styleForFile = !WRONG_FILE.has(error.code);           // (the right file is still to come: it gets the style typed)
    updateStyleUi();
    setBanner("error", `ERROR · ${error.code}`, error.message, error.hint, error.id);
    const parts = [];
    if (error.local) parts.push(h("p", { className: "note" }, "Checked in the browser: the file was not sent to the server."));
    if (error.envelope) parts.push(rawDetails("Response JSON", JSON.stringify(error.envelope, null, 2)));
    else if (error.raw) parts.push(rawDetails(`Response (HTTP ${error.http})`, error.raw));
    els.result.replaceChildren(...parts);
    // the control that had the focus (e.g. Calculate) is gone: Run again takes it, so the keyboard can go on
    if (!document.activeElement || document.activeElement === document.body) els.runAgain.focus({ preventScroll: true });
  }

  function rawDetails(title, text) {
    return h("details", { className: "raw" }, h("summary", {}, title), h("pre", { tabindex: "0" }, text));
  }

  function showReport(report) {
    const status = String(report.status || "");
    releaseResult();
    const ratio = ratioView(report);   // Quince: the size ratio card (null for a customer whose file has sizes)
    const asking = Boolean(ratio && !ratio.applied && ratio.rows.length);   // no ratio sent yet: no lines, the card asks
    if (asking) {
      setBanner("neutral", "Enter the size ratio", `This ${report.customer_name || "Quince"} file has the units of each `
        + "style and colour, but no sizes. Enter each style's size ratio (%) below, then press Calculate.");
    } else if (status === "PASS") setBanner("pass", "PASS — ready for the ERP", report.message);
    else setBanner("warn", `${status || "CHECK FAILED"} — check the problems below before using these lines`, report.message);
    const daysGap = DAYS_GAP[report.customer] || 0;  // 0: the file gives the delivery date itself
    const orders = daysGap ? report.orders.map(inStoreLine) : report.orders;
    const cols = columnsFor(orders);
    const view = {
      report, orders, daysGap, cols, ratio, asking,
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
      epicoms: newEpicoms(),       // Send to Epicoms: the version of this upload, the changes since the one sent last
      steps: stepsView(report, orders),   // Kontoor: its styles, for the card (null for another customer)
    };
    state.view = view;
    clearStyle();                                               // (a style typed was not for another customer's file)
    if (needsStyle(report.customer)) els.styleInput.value = styleShown();    // the style of the lines, as the server wrote it
    updateStyleUi();
    if (view.steps && typeof report.tab === "string" && report.kind === "master") state.tab.chosen = report.tab;
    updateTabUi();
    // (Kontoor: the POs of a file that fits no order that was sent are shown, but there is nothing to send)
    const sendable = !asking && orders.length > 0 && !(view.steps && !view.steps.styles.length);
    els.result.replaceChildren(...[factsEl(view), sourceNote(report), undatedNote(view), problemsEl(report, asking),
      ratio && ratio.rows.length ? ratioCard(view) : null, stepsCard(view), sendable ? epicomsCard(view) : null,
      asking ? null : tabsEl(view)].filter(Boolean));
    if (!asking) {
      renderRows(view, true);
      updateFilterUi(view);
    }
    if (orders.length) {
      updateProgress(view);
      loadFileNumbers(view, state.buyers.get(String(report.customer || "")) || "", false);
    }
    if (sendable) checkEpicoms(view);
    // the lines of a Calculate: its button stays where it was in the window (the facts and problems above the card may
    // have changed height), and keeps the focus
    const after = state.afterRatio;
    state.afterRatio = null;
    if (ratio && state.ratio) {
      state.ratio.undo = null;             // the ratio sent is now the one on screen
      if (ratio.applied) state.ratio.carried = false;
    }
    if (after && after.run === state.run && ratio && ratio.ui.calc) {
      window.scrollBy(0, ratio.ui.calc.getBoundingClientRect().top - after.top);
      ratio.ui.calc.focus({ preventScroll: true });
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
      fact("Customer", [String(name) + (typeof report.account_name === "string" && report.account_name
        ? ` · ${report.account_name}` : ""), report.detected === true ? h("span", { className: "pill" }, "auto-detected") : null],
        "fact-customer"),
    ];
    if (needsStyle(report.customer)) items.push(fact("Style no.", String(report.style || "—"), "fact-style"));
    if (view.steps && report.tab) items.push(fact("Month", String(report.tab), "fact-style"));
    if (isObject(report.files)) {          // two files (Uniqlo): one fact per file
      for (const [key, value] of Object.entries(report.files)) {
        items.push(fact(FILE_LABELS[key] || humanise(key), String(value || "—"), "fact-file"));
      }
    } else {
      items.push(fact("File", String(report.file || (state.files[0] && state.files[0].name) || "—"), "fact-file"));
    }
    if (typeof report.booking_ref === "string" && report.booking_ref) items.push(fact("Booking ref", report.booking_ref, "fact-file"));
    const totals = isObject(report.totals) ? report.totals : { lines: view.orders.length, quantity: view.allUnits };
    const next = report.customer === "next";
    for (const [key, value] of Object.entries(totals)) {
      if (key === "undated_quantity" && !(Number(value) > 0)) continue;
      if (view.asking && key !== "file_quantity") continue;     // Quince before Calculate: no lines yet
      // Quince after Calculate: the units in the file only when some of them are not in the lines
      if (!view.asking && key === "file_quantity" && Number(value) === Number(totals.quantity)) continue;
      // Kiabi: what the supplier confirmed only when the lines do not add up to it
      if (key === "confirmed_quantity" && Number(value) === Number(totals.quantity)) continue;
      // Next: its file_quantity is the Totals of the deliveries added up ("Totals"), only when every delivery has one
      if (next && key === "file_quantity" && !nextTotalsTell(report)) continue;
      // Kontoor: "13 of 36" styles with sizes, and the difference from the master when there is one
      if (view.steps && ["sized_styles", "unsized_styles", "master_quantity"].includes(key)) continue;
      if (view.steps && key === "styles" && totals.sized_styles != null) {
        items.push(fact("Styles with sizes", `${fmtValue(totals.sized_styles)}\u00a0of\u00a0${fmtValue(value)}`, "fact-num"));
        continue;
      }
      if (view.steps && key === "difference") {
        if (value) items.push(fact("Against the master", fmtDiff(value), "fact-num"));
        continue;
      }
      const label = view.daysGap && key === "delivery_dates" ? "In-store dates"
        : next && key === "file_quantity" ? "Totals" : TOTAL_LABELS[key] || humanise(key);
      items.push(fact(label, fmtValue(value), "fact-num"));
    }
    if (view.asking) {                                          // …but the styles and colours to give a ratio
      items.push(fact("Styles", fmtValue(view.ratio.rows.length), "fact-num"),
        fact("Colours", fmtValue(view.ratio.colours), "fact-num"));
    }
    return h("dl", { className: "facts" }, items);
  }

  const fact = (label, value, className) => h("div", { className: `fact ${className}` }, h("dt", {}, label), h("dd", {}, value));

  /** Next: the Totals of its deliveries added up say something only when every delivery has a Total (no warning
      NOT_CHECKED) and they are not 0. */
  function nextTotalsTell(report) {
    const warnings = Array.isArray(report.warnings) ? report.warnings : [];
    return isObject(report.totals) && Number(report.totals.file_quantity) > 0
      && !warnings.some((w) => isObject(w) && w.code === "NOT_CHECKED");
  }

  /** Quince: where the units and the delivery date come from (the file's last month column, its Export Date). */
  function sourceNote(report) {
    const src = isObject(report.source) ? report.source : null;
    const used = src && isObject(src.quantity_column) ? src.quantity_column : null;
    if (src && !used && isObject(src.columns)) return columnsNote(src, report);
    if (!used || typeof used.header !== "string") return null;
    const others = Array.isArray(src.other_quantity_columns) ? src.other_quantity_columns.filter(isObject) : [];
    const kinds = isObject(src.attributes) ? Object.keys(src.attributes).filter((k) => k !== "(blank)") : [];
    let text = `Units: the column “${used.header}” (the last month)${kinds.length > 1 ? `, ${kinds.join(" + ")}` : ""}`;
    if (others.length) {
      text += `; not used: ${others.map((m) => `“${m.header}” (${plural(Number(m.quantity) || 0, "unit", "units")})`).join(", ")}`;
    }
    const date = isObject(src.export_date) ? src.export_date : {};
    if (date.date) text += `. Delivery date: the Export Date ${date.text || ""} → ${date.date}${date.read_as ? ` (${date.read_as})` : ""}`;
    return h("p", { className: "note" }, `${text}.`);
  }

  /** Dockers, Kiabi, Next, Academy and Kontoor: which columns of the sheet the quantity, size and delivery date come from
      (one column can give two of them: Kiabi's size breakdown), the one they are checked with (Kiabi, Next: not when a
      delivery has no Total), the ones not used (Dockers, Academy) and the sheets that are not a PO (Kontoor). */
  function columnsNote(src, report) {
    const from = new Map();                     // heading -> what comes from it
    for (const [key, label] of [["quantity", "quantity"], ["size", "size"], ["delivery_date", "delivery date"]]) {
      const header = isObject(src.columns[key]) && typeof src.columns[key].header === "string" ? src.columns[key].header : "";
      if (header) from.set(header, [...(from.get(header) || []), label]);
    }
    const second = isObject(src.columns.dimension) && src.columns.dimension.header;        // (Kontoor: the size is in two)
    const parts = [...from].map(([header, labels]) => `${labels.join(" and ")} from “${header}”`
      + `${second && labels.includes("size") ? ` and “${second}”` : ""}`);
    const unused = (Array.isArray(src.not_used) ? src.not_used : []).filter((c) => isObject(c) && typeof c.header === "string" && c.header)
      .map((c) => `“${c.header}”${isPositive(c.quantity) ? ` (${plural(c.quantity, "unit", "units")})` : ""}`);
    const sheet = typeof src.sheet === "string" && src.sheet ? `Sheet “${src.sheet}”`
      : Number.isInteger(src.tabs) && src.tabs > 0 ? plural(src.tabs, "PO tab", "PO tabs") : "";
    let text = [sheet, parts.join(", ")].filter(Boolean).join(": ");
    const checked = isObject(src.checked_with) ? src.checked_with : {};
    const told = !(isObject(report) && report.customer === "next") || nextTotalsTell(report);
    if (checked.header && told) text += `. Checked with “${checked.header}” (${plural(Number(checked.quantity) || 0, "unit", "units")})`;
    if (unused.length) text += `${text ? ". " : ""}Not used: ${unused.join(", ")}`;
    const skipped = (Array.isArray(src.skipped_sheets) ? src.skipped_sheets : []).filter((s) => typeof s === "string" && s);
    if (skipped.length) {
      text += `. Not read (no PO in ${skipped.length === 1 ? "it" : "them"}): ${skipped.slice(0, 10).map((s) => `“${s}”`).join(", ")}`
        + `${skipped.length > 10 ? ` and ${nf.format(skipped.length - 10)} more` : ""}`;
    }
    return text ? h("p", { className: "note" }, `${text}.`) : null;
  }

  function undatedNote(view) {
    const [key, name] = view.daysGap ? ["in_store_date", "in-store date"] : ["delivery_date", "delivery date"];
    let count = 0;
    for (const o of view.orders) if (isObject(o) && o[key] == null) count += 1;
    return count ? h("p", { className: "note" }, `${plural(count, "line has", "lines have")} no ${name} in the file.`) : null;
  }

  // ---------------------------------------------------------------- problems

  /** Errors, check failures and warnings. ``asking`` (Quince before Calculate): its "no size ratio" error is left out,
      as the size ratio card asks for it. */
  function problemsEl(report, asking) {
    const list = (v) => (Array.isArray(v) ? v : []);
    const errors = list(report.errors).filter((e) => !(asking && isObject(e) && e.code === "SIZE_RATIO_MISSING"));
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
    // the Changes tab is shown once the check says that this order was sent before (updateChangesTab)
    const tabs = [
      [tab("lines", `Order lines (${nf.format(view.orders.length)})`), panel("lines", linesView(view))],
      [tab("changes", "Changes"), panel("changes", changesView(view))],
      [tab("json", "JSON"), panel("json", jsonView(view))],
    ];
    const index = { lines: 0, changes: 1, json: 2 };
    tabs[index.changes][0].hidden = true;
    const select = (at, focus) => {
      tabs.forEach(([t, p], i) => {
        t.setAttribute("aria-selected", String(i === at));
        t.tabIndex = i === at ? 0 : -1;
        p.hidden = i !== at;
      });
      if (at === index.json) fillJson(view);
      if (at === index.changes) fillChanges(view);
      if (focus) tabs[at][0].focus();
    };
    tabs.forEach(([t], i) => t.addEventListener("click", () => select(i, false)));
    const list = h("div", { className: "tabs", role: "tablist", "aria-label": "Result views" }, tabs.map(([t]) => t));
    list.addEventListener("keydown", (e) => {
      const shown = tabs.map((_, i) => i).filter((i) => !tabs[i][0].hidden);
      const current = shown.findIndex((i) => tabs[i][0].getAttribute("aria-selected") === "true");
      const next = { ArrowRight: current + 1, ArrowLeft: current - 1, Home: 0, End: shown.length - 1 }[e.key];
      if (next === undefined) return;
      e.preventDefault();
      select(shown[(next + shown.length) % shown.length], true);
    });
    Object.assign(view.ui, { selectTab: select, tabIndex: index, tabList: list, changesTab: tabs[index.changes][0] });
    select(index.lines, false);
    return h("div", { className: "views" }, list, tabs.map(([, p]) => p));
  }

  // ---------------------------------------------------------------- order lines table

  function columnsFor(orders) {
    const has = (key) => orders.some((o) => isObject(o) && key in o);
    const cols = [];
    if (has("po")) cols.push({ key: "po", label: "PO" });
    if (has("type")) cols.push({ key: "type", label: "Type" });
    if (has("delivery_no")) cols.push({ key: "delivery_no", label: "Delivery no." });
    if (has("order_plan_number")) cols.push({ key: "order_plan_number", label: "Order plan" });
    if (has("source")) cols.push({ key: "source", label: "Source", display: (v) => SOURCE_LABELS[v] || v });
    if (has("shipment")) cols.push({ key: "shipment", label: "Shipment" });
    cols.push({ key: "style", label: "Style" });
    if (has("master_style")) cols.push({ key: "master_style", label: "Master style" });
    if (has("upc")) cols.push({ key: "upc", label: "UPC" });
    cols.push({ key: "colour", label: "Colour" }, { key: "size", label: "Size" });
    if (orders.some((o) => isObject(o) && o.size_group)) cols.push({ key: "size_group", label: "Size group" });
    if (has("item_option")) cols.push({ key: "item_option", label: "Item / Option" });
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
    if (view.epicoms.lineChange.size) markRow(view, tr, index);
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
    filter.addEventListener("input", () => {
      clearTimeout(view.filterTimer);
      view.filterTimer = setTimeout(() => applyFilterBox(view), 150);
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
    // the lines the table shows, as an Excel file (no lines in the file: no button). One file per press: a held
    // Enter or the 2nd click of a double-click gives no other one.
    ui.excelLabel = h("span", {}, "Download Excel");
    ui.excel = view.orders.length ? h("button", { type: "button", className: "btn btn-excel", onkeydown: noRepeat,
      onclick: (e) => { if (e.detail < 2) downloadExcel(view, e); } }, downloadIcon(), ui.excelLabel) : null;
    ui.excelStatus = h("span", { className: "excel-status", role: "status" });
    const head = h("tr", {}, h("th", { scope: "col", className: "sel" }, ui.headBox),
      view.cols.map((c) => headCell(view, c, c.num ? "num" : null)),
      headCell(view, FILE_COL, "file-cell"));
    view.wrap = h("div", { className: "table-wrap", tabindex: "0", role: "region", "aria-label": "Order lines" },
      h("table", { className: "grid grid-select" }, h("thead", {}, head), view.tbody), view.empty);
    return [view.orders.length ? assignPanel(view) : null,
      h("div", { className: "lines-tools" }, h("div", { className: "lines-find" }, filter, ui.showSeg),
        h("div", { className: "lines-out" }, view.caption, ui.excel, ui.excelStatus)),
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
    updateExcelUi(view);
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

  /** The text of the filter box takes effect (150 ms after the last key; at once for Download Excel). */
  function applyFilterBox(view) {
    clearTimeout(view.filterTimer);
    view.query = view.ui.filter.value.trim();
    applyFilter(view);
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

  /** A lucide icon (24 x 24, drawn with its paths ``ds``), hidden from screen readers. */
  function svgIcon(className, ds) {
    const svg = document.createElementNS(SVG_NS, "svg");
    for (const [k, v] of [["class", className], ["viewBox", "0 0 24 24"], ["aria-hidden", "true"], ["focusable", "false"]]) {
      svg.setAttribute(k, v);
    }
    for (const d of ds) svg.appendChild(document.createElementNS(SVG_NS, "path")).setAttribute("d", d);
    return svg;
  }

  /** The funnel icon (lucide "funnel"); filled when the column is filtered (style.css). */
  const funnelIcon = () => svgIcon("colf-icon", ["M10 20a1 1 0 0 0 .553.895l2 1A1 1 0 0 0 "
    + "14 21v-7a2 2 0 0 1 .517-1.341L21.74 4.67A1 1 0 0 0 21 3H3a1 1 0 0 0-.742 1.67l7.225 7.989A2 2 0 0 1 10 14z"]);
  /** The download icon (lucide "download"). */
  const downloadIcon = () => svgIcon("btn-icon", ["M12 15V3", "M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4", "m7 10 5 5 5-5"]);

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
    // Walmart: work out the delivery dates of the selected lines first; Assign then keeps them
    ui.dates = view.daysGap ? h("button", { type: "button", className: "btn", disabled: true,
      onclick: () => { if (view.selectedCount) askDaysGap(view, null); } }, "Calculate delivery date") : null;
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
        h("div", { className: "assign-actions" }, ui.dates, picker(view), ui.assign, ui.remove, ui.clear)),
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
    let noDate = 0;
    if (n) {
      for (let i = 0; i < view.selected.length; i += 1) {
        if (!view.selected[i]) continue;
        units += quantityOf(view.orders[i]);
        if (view.fileNo[i]) withFile += 1;
        if (view.daysGap && !deliveryOf(view, i)) noDate += 1;
      }
      const hidden = n - inView;
      ui.selection.replaceChildren(h("strong", {}, `${plural(n, "line", "lines")} selected`), ` · ${plural(units, "unit", "units")}`,
        withFile ? ` · ${nf.format(withFile)} already with a file number` : "",
        noDate ? ` · ${nf.format(noDate)} without a delivery date` : "",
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
    if (ui.dates) {
      ui.dates.disabled = !n;
      ui.dates.title = n ? `Work out the delivery dates of the ${plural(n, "selected line", "selected lines")}`
        + " (in-store date minus the days gap)" : "Select lines in the table first";
    }
  }

  // ---- assigning

  /** Assign was pressed. Walmart: when a selected line has no delivery date yet (Calculate delivery date was not
      used for it), the pop-up asks for the days gap first; lines that have one keep it. */
  function startAssign(view) {
    if (!view.picked || !view.selectedCount) return;
    if (view.daysGap && selectedIndexes(view).some((i) => !deliveryOf(view, i) && isIsoDate(inStoreOf(view, i)))) {
      askDaysGap(view, view.picked);
    } else {
      assignSelected(view, view.picked);
    }
  }

  /** Give the selected lines this file number (null: remove their file number). One step can be undone.
      Walmart: ``dates`` (in-store date -> delivery date) gives the lines without a delivery date one; a delivery
      date already there (Calculate delivery date) is kept, also when the file number is removed. */
  function assignSelected(view, fileNo, dates) {
    const indexes = selectedIndexes(view);
    if (!indexes.length || (fileNo !== null && !fileNo)) return;
    const before = indexes.map((i) => view.fileNo[i]);
    const datesBefore = view.daysGap ? indexes.map((i) => deliveryOf(view, i)) : null;
    const given = new Set();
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
      if (view.daysGap && fileNo) {
        const date = dates && !deliveryOf(view, i) ? dates.get(inStoreOf(view, i)) : null;
        if (date) { setDelivery(view, i, date); given.add(date); }
        if (!deliveryOf(view, i)) undated += 1;
      }
    }
    view.undo = { indexes, before, datesBefore };
    setSelection(view, indexes, false);
    view.anchor = -1;
    const dateList = [...given].sort();
    const message = fileNo
      ? `${fileNo} given to ${plural(indexes.length, "line", "lines")} (${plural(units, "unit", "units")})`
        + `${moved ? `; ${nf.format(moved)} of them had another file number` : ""}`
        + `${dateList.length ? `; delivery ${dateList.length === 1 ? "date" : "dates"} ${dateList.join(", ")}` : ""}`
        + `${undated ? `; no delivery date for ${plural(undated, "line", "lines")} without an in-store date` : ""}.`
      : `File number removed from ${plural(removed, "line", "lines")}.`;
    changedFileNumbers(view, message, true);
  }

  /** Walmart, Calculate delivery date: give the selected lines the delivery dates of the pop-up (in-store date ->
      delivery date), whether they have a file number or not. The lines stay selected, ready for Assign. */
  function setDeliveryDates(view, dates) {
    const indexes = selectedIndexes(view);
    if (!indexes.length) return;
    const before = indexes.map((i) => view.fileNo[i]);
    const datesBefore = indexes.map((i) => deliveryOf(view, i));
    const given = new Set();
    let dated = 0;
    for (const i of indexes) {
      const date = dates.get(inStoreOf(view, i));
      if (!date) continue;
      setDelivery(view, i, date);
      given.add(date);
      dated += 1;
    }
    if (dated) view.undo = { indexes, before, datesBefore };
    const dateList = [...given].sort();
    const undated = indexes.length - dated;
    const message = (dated
      ? `Delivery ${dateList.length === 1 ? "date" : "dates"} ${dateList.join(", ")} set for ${plural(dated, "line", "lines")}`
      : "No delivery date set")
      + `${undated ? `; ${plural(undated, "line has", "lines have")} no in-store date` : ""}.`
      + `${dated ? " Now choose a file number and Assign." : ""}`;
    changedFileNumbers(view, message, dated > 0);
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
  const inStoreOf = (view, i) => (isObject(view.orders[i]) ? view.orders[i].in_store_date : null);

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
    updateEpicomsUi(view);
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

  /** Lines have a file number that was not sent to Epicoms, copied or downloaded as JSON since the last change
      (Download Excel does not count: the JSON is what goes into the ERP). */
  const hasUnsaved = (view) => Boolean(view && (view.assigned > 0 || (view.steps && view.steps.edited))
    && view.savedVersion !== view.version);

  /** May the result on screen be replaced? Asks first when file numbers would be lost. */
  function confirmDiscard() {
    const view = state.view;
    if (!hasUnsaved(view)) return true;
    const typed = Boolean(view.steps && view.steps.edited);
    const what = [view.assigned ? `${plural(view.assigned, "line has", "lines have")} a file number` : "",
      typed ? "colours were typed" : ""].filter(Boolean).join(" and ");
    return window.confirm(`${what[0].toUpperCase()}${what.slice(1)} that ${typed ? "were" : "was"} not sent to Epicoms, copied or `
      + `downloaded as JSON yet (JSON tab; the Excel file does not count). Discard ${typed ? "this" : "these file numbers"} and `
      + "continue?");
  }

  /** Another file was chosen. Kontoor: the next file is read on top of the version sent last, so what is on screen must
      be sent first, or it is not in the next result; asks when it was not. */
  function confirmNextFile() {
    const view = state.view;
    const ep = view && view.epicoms;
    if (!view || !view.steps || !ep.ui || ep.sent || String(view.report.status || "") !== "PASS"
        || (ep.check && isObject(ep.check.previous) && !ep.changes.length)) return confirmDiscard();
    const previous = ep.check && isObject(ep.check.previous) ? ep.check.previous : null;
    const [what, left] = ep.changes.length && ep.changes.every((c) => c.change === "coloured") ? ["The colours typed here were", "they are"]
      : view.report.kind === "po" ? [`The sizes of '${view.report.file}' were`, "these sizes are"]
        : previous ? [`The changes of '${view.report.tab}' since version ${previous.version} were`, "they are"]
          : [`The order '${view.report.tab}' was`, "this order is"];
    return window.confirm(`${what} not sent to Epicoms yet. The next file is read on top of the version sent last, so without `
      + `sending ${left} not in it.\n\nContinue without sending?`);
  }

  // ---------------------------------------------------------------- Walmart: the days gap pop-up

  /** Ask how many days before the in-store date the goods are delivered, one row per in-store date of the
      selected lines: in store (read only) | days gap | delivery date. Cancel and Escape change nothing.
      ``fileNo`` null (Calculate delivery date): every selected line, OK sets the delivery dates only.
      With a file number (Assign): only the lines without a delivery date yet, OK assigns. */
  function askDaysGap(view, fileNo) {
    const gaps = new Map();       // in-store date -> the days gap its lines have now (null: none, or not all the same)
    let undated = 0;
    let kept = 0;
    for (const i of selectedIndexes(view)) {
      const inStore = inStoreOf(view, i);
      if (!isIsoDate(inStore)) { undated += 1; continue; }
      const delivery = deliveryOf(view, i);
      if (fileNo && delivery) { kept += 1; continue; }        // Assign keeps a delivery date already there
      const gap = delivery ? daysBetween(delivery, inStore) : null;
      gaps.set(inStore, gaps.has(inStore) && gaps.get(inStore) !== gap ? null : gap);
    }
    const rows = [...gaps.keys()].sort().map((inStore) => gapRow(inStore, gaps.get(inStore) ?? view.daysGap));
    if (!rows.length) {                                       // no in-store date to count from
      if (fileNo) assignSelected(view, fileNo, new Map());
      else view.ui.status.textContent = "The selected lines have no in-store date, so no delivery date.";
      return;
    }

    const title = fileNo ? `Assign ${fileNo} to ${plural(view.selectedCount, "line", "lines")}`
      : `Delivery dates of ${plural(view.selectedCount, "line", "lines")}`;
    const dialog = h("dialog", { className: "gap-dialog", "aria-labelledby": "gap-title" },
      h("form", { method: "dialog" },
        h("h2", { id: "gap-title" }, title),
        h("p", { className: "gap-note" }, "Delivery date = in-store date minus the days gap."),
        kept ? h("p", { className: "gap-note" },
          `${plural(kept, "selected line already has", "selected lines already have")} a delivery date and keep it.`) : null,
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
      const dates = new Map(rows.map((row) => [row.inStore, row.delivery]));
      if (fileNo) assignSelected(view, fileNo, dates);
      else setDeliveryDates(view, dates);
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

  // ---------------------------------------------------------------- Quince: the size ratio
  // A Quince file has the units of each style and colour but no sizes: Quince mails the size ratio (% per size). The card
  // "Size ratio %" lists the file's styles with units, a box per size (ratio_sizes of GET /api/customers) and the Total,
  // which must be 100% (± RATIO_TOLERANCE), counted exactly as the server counts (on the decimals typed, no rounding).
  // "All styles" fills a column for every style. A row or a block copied from the mail (or Excel) can be pasted into a box,
  // as in Excel; a heading row of size names places the values under those sizes, and lines without a percentage (blank
  // lines, titles) are skipped. A row being typed in is not marked wrong until the cursor leaves it. Calculate reads the
  // file again with the ratio (field size_ratio; the result stays on screen meanwhile): the server splits each colour's
  // units into whole units per size, keeping the colour's total, and the lines, file numbers and JSON then work as for
  // every other customer. The percentages typed are kept per style: Run again sends the ratio again, and another Quince
  // file starts with the same percentages for its styles (a note asks to check them), but without lines until Calculate.

  const ratioSizesOf = (id) => { const c = customerById(id); return c && Array.isArray(c.ratioSizes) ? c.ratioSizes : []; };
  const fileKey = (file) => `${file.name}|${file.size}|${file.lastModified}`;
  const newRatio = (key) => ({ key, values: new Map(), all: new Map(), applied: null, undo: null, carried: false });
  const hasText = (texts) => [...texts].some((t) => String(t || "").trim());
  const ratioCell = (el) => (el instanceof HTMLInputElement && el.classList.contains("ratio-input")
    ? { row: Number(el.dataset.r), col: Number(el.dataset.c) } : null);
  const anyModifier = (e) => e.shiftKey || e.altKey || e.ctrlKey || e.metaKey;

  /** The size ratio to send with the file(s), or null (a customer whose file has sizes, or before Calculate). Another
      file never gets the ratio of the last one sent, only the percentages typed (to be checked, then Calculate). */
  function ratioToUpload(customer, files) {
    if (!ratioSizesOf(customer).length) return null;
    const key = fileKey(files[0]);
    if (!state.ratio || state.ratio.key !== key) {
      const old = state.ratio;
      state.ratio = newRatio(key);
      if (old && (hasText(old.all.values()) || [...old.values.values()].some((m) => hasText(m.values())))) {
        Object.assign(state.ratio, { values: old.values, all: old.all, carried: true });
      }
    }
    return state.ratio.applied;
  }

  /** A Calculate gave no result (cancelled, or an error): Run again then sends the ratio of the result shown before it
      (none: the card asks again). A ratio that the server refused (BAD_REQUEST) is not sent again. */
  function undoCalculate(error) {
    state.calculating = null;
    state.afterRatio = null;
    const r = state.ratio;
    if (!r) return;
    if (r.undo) {
      r.applied = r.undo.applied;
      r.undo = null;
    } else if (error && error.code === "BAD_REQUEST") r.applied = null;
  }

  /** What the card shows (null when the customer's file has sizes): the styles with units, in the file's order, and
      whether the lines on screen were made with a ratio. */
  function ratioView(report) {
    const sizes = ratioSizesOf(report.customer);
    if (!sizes.length || !Array.isArray(report.styles)) return null;
    if (!state.ratio) state.ratio = newRatio(state.files[0] ? fileKey(state.files[0]) : "");
    const view = { sizes, rows: [], idle: [], units: 0, colours: 0, applied: report.size_ratio != null, ui: {},
      editing: null, reveal: false };    // editing: the row typed in (-1 All styles); reveal: show every mistake now
    for (const s of report.styles) {
      if (!isObject(s) || typeof s.style !== "string" || !s.style) continue;
      const units = Number(s.quantity);
      if (!(units > 0)) { view.idle.push(s.style); continue; }
      const colours = Array.isArray(s.colours) ? s.colours.filter((c) => isObject(c) && Number(c.quantity) > 0).length : 0;
      // the server's ratio of a style that has none typed on this page (a report made with a ratio the page does not have)
      if (!state.ratio.values.has(s.style) && isObject(s.ratio)) {
        state.ratio.values.set(s.style, new Map(sizes.map((z) => [z, s.ratio[z] == null ? "" : String(s.ratio[z])])));
      }
      view.rows.push({ style: s.style, product: typeof s.product_name === "string" ? s.product_name : "", units, colours,
        el: null, inputs: [], total: null, sum: null, why: null });
      view.units += units;
      view.colours += colours;
    }
    return view;
  }

  /** A Total cell: the sum, and the reason a row is wrong for screen readers (the row's boxes point to it). */
  function totalCell(id) {
    const sum = h("span", { className: "ratio-sum" });
    const why = h("span", { className: "visually-hidden", id });
    return { cell: h("td", { className: "num ratio-total" }, sum, why), sum, why };
  }

  function ratioCard(view) {
    const r = view.ratio;
    const ui = r.ui;
    const th = (text, className) => h("th", { scope: "col", className }, text);
    ui.allInputs = r.sizes.map((size, k) => ratioInput(-1, k, `All styles: ${size} %`, state.ratio.all.get(size) || ""));
    ui.allTotal = totalCell("ratio-why-all");
    const all = h("tr", { className: "ratio-all" },
      h("th", { scope: "row" }, h("span", { className: "ratio-style" }, "All styles"),
        h("span", { className: "ratio-product" }, "Fills the column for every style")),
      h("td", { className: "num ratio-units" }, nf.format(r.units)),
      ui.allInputs.map((input) => h("td", {}, input)), ui.allTotal.cell);
    let kept = false;
    const rows = r.rows.map((row, i) => {
      const typed = state.ratio.values.get(row.style);
      if (typed && hasText(typed.values())) kept = true;
      row.inputs = r.sizes.map((size, k) => ratioInput(i, k, `${row.style}: ${size} %`, typed ? typed.get(size) || "" : ""));
      ({ cell: row.total, sum: row.sum, why: row.why } = totalCell(`ratio-why-${i}`));
      row.el = h("tr", { className: "ratio-row" },
        h("th", { scope: "row" }, h("span", { className: "ratio-style", title: row.style }, row.style),
          row.product ? h("span", { className: "ratio-product", title: row.product }, row.product) : null),
        h("td", { className: "num ratio-units", title: plural(row.colours, "colour", "colours") }, nf.format(row.units)),
        row.inputs.map((input) => h("td", {}, input)), row.total);
      return row.el;
    });
    const table = h("table", { className: "ratio-table" },
      h("thead", {}, h("tr", {}, th("Style"), th("Units", "num"), r.sizes.map((size) => th(size, "num")), th("Total", "num"))),
      h("tbody", {}, all, rows));
    table.addEventListener("input", (e) => onRatioInput(view, e));
    table.addEventListener("paste", (e) => onRatioPaste(view, e));
    table.addEventListener("keydown", (e) => onRatioKey(view, e));
    // a row turns red only when the cursor leaves it (or on Calculate): not at the first number typed
    table.addEventListener("focusin", (e) => {
      const at = ratioCell(e.target);
      if (at && r.editing !== at.row) { r.editing = at.row; updateRatioUi(view); }
    });
    table.addEventListener("focusout", (e) => {
      if (ratioCell(e.relatedTarget) || r.editing === null) return;      // to another box: its focusin follows
      r.editing = null;
      updateRatioUi(view);
    });
    ui.status = h("p", { className: "ratio-status", "aria-live": "polite" });
    ui.clear = h("button", { type: "button", className: "btn btn-quiet", onclick: () => clearRatio(view) }, "Clear");
    // one Calculate per double-click (the 2nd click lands on the new button) or per held Enter
    ui.calc = h("button", { type: "button", className: "btn btn-primary", onkeydown: noRepeat,
      onclick: (e) => { if (e.detail < 2) calculate(view); } }, "Calculate");
    const card = h("section", { className: "card ratio", "aria-labelledby": "ratio-title" },
      h("div", { className: "ratio-head" }, h("h2", { id: "ratio-title" }, "Size ratio %"),
        h("p", { className: "ratio-sub" }, "The file has no sizes. Type each style's percentages from the buyer's mail, or "
          + "copy a row of the mail and paste it into the first box. Calculate splits each colour's units by its style's "
          + "ratio into whole units per size; the colour's total stays the same.")),
      kept && state.ratio.carried && !r.applied ? h("p", { className: "ratio-carried" }, "The percentages typed for the "
        + "previous file are kept for the same styles: check them against the buyer's mail, then press Calculate.") : null,
      h("div", { className: "ratio-wrap" }, table),
      r.idle.length ? h("p", { className: "ratio-note" },
        `Not listed: ${plural(r.idle.length, "style", "styles")} without units (${r.idle.join(", ")}).`) : null,
      h("div", { className: "ratio-foot" }, ui.status, h("div", { className: "ratio-actions" }, ui.clear, ui.calc)));
    updateRatioUi(view);
    return card;
  }

  /** A percentage box; row -1 is "All styles". */
  function ratioInput(row, col, label, value) {
    return h("input", { type: "text", inputmode: "decimal", className: "input ratio-input", autocomplete: "off",
      spellcheck: "false", maxlength: "12", "aria-label": label, "data-r": row, "data-c": col, value });
  }

  /** A percentage as typed or pasted ("10.3", "10.3%", "10,3", "010.30") in a plain form ("10.3"); null when it is not
      a percentage from 0 to 100. The server reads the same text the same way. */
  function pctText(text) {
    let s = String(text).trim().replace(/%$/, "").trim();
    if (s.split(",").length === 2 && !s.includes(".")) s = s.replace(",", ".");
    if (!/^(?:\d+\.?\d*|\.\d+)$/.test(s)) return null;
    let [whole, frac = ""] = s.split(".");
    whole = whole.replace(/^0+(?=\d)/, "") || "0";
    frac = frac.replace(/0+$/, "");
    const plain = frac ? `${whole}.${frac}` : whole;
    const v = Number(plain);
    return Number.isFinite(v) && v >= 0 && v <= 100 ? plain : null;
  }

  /** The exact sum of plain percentage texts: [the sum in units of 10^-scale (a BigInt), scale]. */
  function exactSum(texts) {
    const scale = Math.max(0, ...texts.map((t) => (t.split(".")[1] || "").length));
    let sum = 0n;
    for (const t of texts) {
      const [whole, frac = ""] = t.split(".");
      sum += BigInt(`${whole}${frac.padEnd(scale, "0")}`);
    }
    return [sum, scale];
  }

  /** (1005004n, 4) -> "100.5004". */
  function decimalText(units, scale) {
    if (!scale) return units.toString();
    const digits = units.toString().padStart(scale + 1, "0");
    return `${digits.slice(0, -scale)}.${digits.slice(-scale)}`.replace(/\.?0+$/, "");
  }

  /** The percentages of one row: empty, ok (adds up to 100 ± RATIO_TOLERANCE) or bad (why; sumOnly: every box is a
      percentage but the sum is wrong; wrong: the boxes that are not percentages), with the plain text per size. */
  function ratioState(texts, sizes) {
    const values = [];
    const wrong = [];
    texts.forEach((text, k) => {
      const plain = pctText(text);
      if (String(text || "").trim() && plain === null) wrong.push(k);
      values.push(plain === null ? "0" : plain);
    });
    const [sum, scale] = exactSum(values);
    const st = { state: "ok", values, wrong, sum, scale, sumOnly: false, why: "" };
    if (!hasText(texts)) return { ...st, state: "empty" };
    if (wrong.length) {
      return { ...st, state: "bad", why: `${sizes[wrong[0]]}: “${String(texts[wrong[0]]).trim()}” is not a percentage from 0 to 100` };
    }
    const one = 10n ** BigInt(scale);
    const off = sum > 100n * one ? sum - 100n * one : 100n * one - sum;
    if (sum === 0n) return { ...st, state: "bad", sumOnly: true, why: "every size is 0%" };
    if (2n * off > BigInt(Math.round(2 * RATIO_TOLERANCE)) * one) {
      return { ...st, state: "bad", sumOnly: true, why: `adds up to ${decimalText(sum, scale)}%, not 100%` };
    }
    return st;
  }

  function ratioRowState(view, row) {
    const typed = state.ratio.values.get(row.style);
    const st = ratioState(view.ratio.sizes.map((size) => (typed ? typed.get(size) || "" : "")), view.ratio.sizes);
    if (st.state !== "empty" && row.style.trim() === "*") {   // the API reads "*" as every style
      return { ...st, state: "bad", sumOnly: false, why: "a style named * cannot be given a ratio on this page" };
    }
    return st;
  }

  /** The ratio to send: {style: {size: percent as typed}} of the styles that add up to 100%; null while a style is wrong
      or none is typed. */
  function ratioToSend(view) {
    const out = Object.create(null);           // (a style named "__proto__" stays a style)
    let any = false;
    for (const row of view.ratio.rows) {
      const st = ratioRowState(view, row);
      if (st.state === "bad") return null;
      if (st.state !== "ok") continue;
      out[row.style] = Object.fromEntries(view.ratio.sizes.map((size, k) => [size, st.values[k]]));
      any = true;
    }
    return any ? out : null;
  }

  /** Show a row's Total (shown: empty, ok, typing or bad) and mark its boxes. */
  function showRow(total, inputs, st, shown) {
    total.sum.textContent = shown === "empty" ? "—" : `${decimalText(st.sum, st.scale)}%`;
    total.cell.className = `num ratio-total${shown === "ok" ? " is-ok" : shown === "bad" ? " is-bad" : ""}`;
    total.cell.title = shown === "bad" ? st.why.replace(/^./, (c) => c.toUpperCase())
      : shown === "ok" ? "Adds up to 100%" : shown === "typing" ? "The percentages must add up to 100%" : "No ratio typed yet";
    total.why.textContent = shown === "bad" ? st.why : "";
    inputs.forEach((input, k) => {
      if (shown === "bad" && (st.wrong.length ? st.wrong.includes(k) : true)) {
        input.setAttribute("aria-invalid", "true");
        input.setAttribute("aria-describedby", total.why.id);
      } else {
        input.removeAttribute("aria-invalid");
        input.removeAttribute("aria-describedby");
      }
    });
  }

  /** Each style's Total, the rows in red, the status line and the buttons. */
  function updateRatioUi(view) {
    const r = view.ratio;
    const ui = r.ui;
    let ok = 0;
    let typing = 0;
    let typed = false;
    let emptyUnits = 0;
    const bad = [];
    const empty = [];
    r.rows.forEach((row, i) => {
      const st = ratioRowState(view, row);
      // a sum that is not 100 yet, in the row typed in (every row while "All styles" is typed in): not red yet
      const shown = st.state === "bad" && st.sumOnly && !r.reveal && (r.editing === i || r.editing === -1) ? "typing" : st.state;
      showRow({ cell: row.total, sum: row.sum, why: row.why }, row.inputs, st, shown);
      row.el.classList.toggle("is-bad", shown === "bad");
      if (row.inputs.some((input) => input.value.trim())) typed = true;
      if (shown === "ok") ok += 1;
      else if (shown === "bad") bad.push({ style: row.style, why: st.why });
      else if (shown === "typing") typing += 1;
      else { empty.push(row.style); emptyUnits += row.units; }
    });
    // the All styles row: its own Total, as a check of what is typed there
    const allTexts = r.sizes.map((size, k) => ui.allInputs[k].value);
    const all = ratioState(allTexts, r.sizes);
    const allShown = all.state === "bad" && all.sumOnly && !r.reveal && r.editing === -1 ? "typing" : all.state;
    showRow(ui.allTotal, ui.allInputs, all, allShown);
    if (all.state === "empty") ui.allTotal.sum.textContent = "";
    if (hasText(allTexts)) typed = true;

    const sending = bad.length || typing ? null : ratioToSend(view);
    const changed = !r.applied || JSON.stringify(sending) !== JSON.stringify(state.ratio.applied);
    const totals = isObject(view.report.totals) ? view.report.totals : {};
    let text;
    let kind = "";
    if (bad.length) {
      text = `${bad[0].style}: ${bad[0].why}.${bad.length > 1 ? ` ${plural(bad.length - 1, "other style", "other styles")} too.` : ""}`
        + " A style's percentages must add up to 100.";
      kind = "is-error";
    } else if (typing) text = "A style's percentages must add up to 100.";
    else if (!ok) {
      text = r.applied ? "Every percentage was cleared: the order lines below are still those of the last calculation."
        : "Type the size ratio of each style: its percentages add up to 100.";
    } else if (r.applied && !changed) {
      text = `Calculated: ${plural(Number(totals.lines) || 0, "order line", "order lines")}, ${plural(Number(totals.quantity) || 0, "unit", "units")}.`
        + (empty.length ? ` ${plural(empty.length, "style has", "styles have")} no ratio: ${empty.join(", ")}.` : "");
    } else {
      text = (r.applied ? "Changed since the last calculation. " : "")
        + `${nf.format(ok)} of ${plural(r.rows.length, "style has", "styles have")} a size ratio.`
        + (empty.length ? ` Without one, ${empty.length === 1 ? "the other style's" : `the other ${nf.format(empty.length)} styles'`} `
          + `${plural(emptyUnits, "unit gets", "units get")} no order lines.` : "")
        + " Press Calculate.";
      kind = r.applied ? "is-warn" : "";
    }
    if (ui.status.textContent !== text) ui.status.textContent = text;   // (read out by screen readers when it changes)
    ui.status.className = `ratio-status${kind ? ` ${kind}` : ""}`;
    ui.calc.disabled = !sending;
    ui.calc.textContent = r.applied ? "Calculate again" : "Calculate";
    ui.calc.title = sending ? "Split the units into sizes by this ratio"
      : bad.length || typing ? "Every style typed must add up to 100% first" : "Type a size ratio first";
    ui.clear.disabled = !typed;
  }

  /** Typing in a box: a style's box keeps what was typed; an "All styles" box gives every style the same. */
  function onRatioInput(view, e) {
    const at = ratioCell(e.target);
    if (!at) return;
    const r = view.ratio;
    const size = r.sizes[at.col];
    if (at.row < 0) {
      state.ratio.all.set(size, e.target.value);
      for (const row of r.rows) setRatioText(row, size, at.col, e.target.value, true);
    } else setRatioText(r.rows[at.row], size, at.col, e.target.value, false);
    r.reveal = false;
    updateRatioUi(view);
  }

  /** Keep ``text`` as a style's percentage of ``size`` (and show it in its box when ``show``). */
  function setRatioText(row, size, col, text, show) {
    let typed = state.ratio.values.get(row.style);
    if (!typed) {
      typed = new Map();
      state.ratio.values.set(row.style, typed);
    }
    typed.set(size, text);
    if (show) row.inputs[col].value = text;
  }

  /** Paste: a block copied from the mail or Excel (cells split by tabs, else by spaces; rows by line breaks) fills the
      boxes from the one pasted into, to the right and down, as in Excel ("All styles": its first line, for every style).
      A heading row of size names (XS S M …) puts the values under those sizes instead. Lines without a percentage (a
      blank line, a title) are skipped, and so are the empty cells at the end of a line. A single value: the browser. */
  function onRatioPaste(view, e) {
    const at = ratioCell(e.target);
    if (!at || !e.clipboardData) return;
    const r = view.ratio;
    let grid = e.clipboardData.getData("text/plain").replace(/\r\n?/g, "\n").split("\n").map((line) => {
      const cells = (line.includes("\t") ? line.split("\t") : line.replace(/\s+%/g, "%").trim().split(/\s+/))
        .map((cell) => cell.trim());
      while (cells.length && !cells[cells.length - 1]) cells.pop();
      return cells;
    });
    const sizeAt = (cell) => r.sizes.findIndex((size) => size.toLowerCase() === cell.toLowerCase());
    let columns = null;                               // from a heading row: cell k goes to the size columns[k]
    const head = grid.findIndex((cells) => cells.length > 0);
    if (head >= 0 && grid[head].every((cell) => !cell || sizeAt(cell) >= 0)) {
      columns = grid[head].map((cell) => (cell ? sizeAt(cell) : -1));
      grid = grid.slice(head + 1);
    }
    grid = grid.filter((cells) => cells.some((cell) => pctText(cell) !== null));
    if (!columns && grid.length < 2 && (!grid.length || grid[0].length < 2)) return;
    e.preventDefault();
    grid.forEach((cells, dr) => {
      if (at.row < 0 && dr > 0) return;
      const row = at.row < 0 ? null : r.rows[at.row + dr];
      if (at.row >= 0 && !row) return;
      cells.forEach((cell, dc) => {
        const col = columns ? (dc < columns.length ? columns[dc] : -1) : at.col + dc;
        if (col < 0 || col >= r.sizes.length) return;
        if (row) setRatioText(row, r.sizes[col], col, cell, true);
        else {
          r.ui.allInputs[col].value = cell;
          state.ratio.all.set(r.sizes[col], cell);
          for (const style of r.rows) setRatioText(style, r.sizes[col], col, cell, true);
        }
      });
    });
    r.reveal = false;
    updateRatioUi(view);
  }

  /** Enter: Calculate. ↑ ↓: the same size in the row above or below (with Shift, Ctrl, Alt: as in any text box). */
  function onRatioKey(view, e) {
    const at = ratioCell(e.target);
    if (!at || anyModifier(e)) return;
    if (e.key === "Enter") {
      e.preventDefault();
      if (!e.repeat) calculate(view);
      return;
    }
    if (e.key !== "ArrowDown" && e.key !== "ArrowUp") return;
    const r = view.ratio;
    const row = at.row + (e.key === "ArrowDown" ? 1 : -1);
    const next = row === -1 ? r.ui.allInputs[at.col] : row >= 0 && r.rows[row] ? r.rows[row].inputs[at.col] : null;
    if (!next) return;
    e.preventDefault();
    next.focus();
    next.select();
  }

  /** Calculate: read the file again with this ratio; the server splits the units (asks first when file numbers given
      to the lines on screen would be lost). With a style still wrong, its mistake is shown instead. */
  function calculate(view) {
    const r = view.ratio;
    if (state.busy || state.view !== view || !r || !r.ui.calc) return;
    const ratio = ratioToSend(view);
    if (!ratio) {
      r.reveal = true;
      updateRatioUi(view);
      return;
    }
    if (!confirmDiscard()) return;
    state.ratio.undo = { applied: state.ratio.applied };
    state.ratio.applied = ratio;
    state.calculating = { top: r.ui.calc.getBoundingClientRect().top };
    r.ui.status.textContent = "Calculating…";
    r.ui.status.className = "ratio-status";
    run();
  }

  /** Clear every box. The lines on screen stay until the next Calculate; Run again reads the file without a ratio. */
  function clearRatio(view) {
    if (!window.confirm("Clear every percentage of the size ratio?")) return;
    for (const row of view.ratio.rows) state.ratio.values.set(row.style, new Map());  // (not filled again from the server)
    state.ratio.all.clear();
    state.ratio.applied = null;
    state.ratio.carried = false;
    for (const input of view.ratio.ui.allInputs) input.value = "";
    for (const row of view.ratio.rows) for (const input of row.inputs) input.value = "";
    view.ratio.reveal = false;
    updateRatioUi(view);
    if (view.ratio.ui.allInputs[0]) view.ratio.ui.allInputs[0].focus();
  }

  // ---------------------------------------------------------------- Kontoor: an order in two steps
  // Step 1, the master file: the order without sizes. Step 2, the PO files: each fills in the sizes of its styles. The card
  // above "Epicoms" says how many styles have sizes, has a box for the colour of every exception style (its colour is not
  // the style number, so it is typed here; GET / POST /api/kontoor/exceptions keeps the list of these styles), and lists
  // the styles whose PO quantity differs from the master and the POs that were not used.

  /** The styles of a Kontoor report with their order lines; null for another customer. */
  function stepsView(report, orders) {
    if (!twoSteps(report.customer)) return null;
    const lines = new Map();
    const keyOf = (o) => `${o.style}\u0001${o.delivery_date}`;
    orders.forEach((o, i) => {
      if (!isObject(o)) return;
      if (lines.has(keyOf(o))) lines.get(keyOf(o)).push(i);
      else lines.set(keyOf(o), [i]);
    });
    const styles = (Array.isArray(report.styles) ? report.styles : []).filter(isObject)
      .map((s) => ({ s, lines: lines.get(keyOf(s)) || [] }));
    return { styles, list: null, listBusy: false, carried: false, edited: false, timer: 0, ui: {} };
  }

  const typedColours = (view) => (view.steps ? view.steps.styles.filter((row) => row.s.needs_colour && row.s.colour).length : 0);

  function stepsCard(view) {
    if (!view.steps) return null;
    const parts = [...(view.steps.styles.length ? [stepsHead(view), coloursPart(view), masterPart(view)] : []),
      notUsedPart(view.report)].filter(Boolean);
    return parts.length ? h("section", { className: "card steps", "aria-label": "Kontoor order" }, parts) : null;
  }

  /** Which step this is, and how many styles have their sizes. */
  function stepsHead(view) {
    const styles = view.steps.styles;
    const sized = styles.filter((row) => Number(row.s.sizes) > 0).length;
    const left = styles.length - sized;
    const first = !sized;
    const pass = String(view.report.status || "") === "PASS";
    const fill = h("span", { className: "bar-fill" });
    fill.style.width = `${(sized / styles.length) * 100}%`;
    return h("div", { className: "steps-part" },
      h("h2", {}, first ? "Step 1 of 2: the order without sizes" : "Step 2 of 2: the sizes"),
      h("p", { className: "steps-sub" }, !pass ? "This result cannot be sent: see the problems above."
        : first ? "Send it to Epicoms now; every size stays empty. When a PO file comes, upload it "
        + "here too: it fills in the sizes of its styles, and you send the order again as the next version."
        : left ? "Send this version, then upload the next PO file: it is read on top of the version sent last."
          : "Every style has its sizes. A PO file that comes again replaces the sizes of its POs."),
      first ? null : h("div", { className: "assign-progress" },
        h("div", { className: `bar assign-bar${left ? "" : " is-done"}`, role: "progressbar", "aria-label": "Styles with sizes",
          "aria-valuemin": "0", "aria-valuemax": String(styles.length), "aria-valuenow": String(sized) }, fill),
        h("p", { className: `assign-progress-text${left ? "" : " is-done"}` },
          `${nf.format(sized)} of ${plural(styles.length, "style has", "styles have")} sizes${left ? ` · ${nf.format(left)} to go` : ""}`,
          left ? h("button", { type: "button", className: "link-btn", onclick: () => showUnsized(view) }, "Show them") : null)));
  }

  /** Filter the table to the styles without sizes. */
  function showUnsized(view) {
    closeColumnFilter(true, false);
    view.ui.selectTab(view.ui.tabIndex.lines, false);
    view.query = "";
    view.ui.filter.value = "";
    view.colFilters.clear();
    view.show = "all";
    for (const input of view.ui.showSeg.querySelectorAll("input")) input.checked = input.value === "all";
    setFilter(view, "size", new Set([BLANK]));
    view.wrap.scrollIntoView({ block: "center" });
    view.wrap.focus({ preventScroll: true });
  }

  /** The colours that are typed by hand: a box per exception style of this order, and the list of these styles. */
  function coloursPart(view) {
    const { ui } = view.steps;
    ui.colourCount = h("span", { className: "steps-count" });
    ui.colourGrid = h("div", { className: "colour-grid" });
    ui.colourNone = h("p", { className: "steps-sub" }, "No style of this order is an exception style: every colour is the style number.");
    ui.listSummary = h("summary", {}, "Exception styles");
    ui.listChips = h("div", { className: "exc-list" });
    ui.listAdd = h("input", { type: "text", className: "input exc-input", maxlength: "40", autocomplete: "off", spellcheck: "false",
      placeholder: "Style, e.g. 201WAAL", "aria-label": "Add an exception style" });
    ui.listAdd.addEventListener("keydown", (e) => {
      if (e.key === "Enter" && !e.isComposing) { e.preventDefault(); if (!e.repeat) addException(view); }
    });
    ui.listButton = h("button", { type: "button", className: "btn", onclick: () => addException(view) }, "Add");
    ui.listStatus = h("p", { className: "exc-status", role: "status" });
    ui.colourGrid.addEventListener("input", (e) => {
      const row = view.steps.styles[Number(e.target.dataset.k)];
      if (row) setColour(view, row, e.target.value);
    });
    drawColours(view);
    loadExceptions(view);
    return h("div", { className: "steps-part" }, h("h3", {}, "Colours to type in", ui.colourCount), ui.colourNone, ui.colourGrid,
      h("details", { className: "used" }, ui.listSummary,
        h("p", { className: "steps-sub" }, "The colour of these styles is not the style number, so it is typed by hand. The list is "
          + "kept on the server and counts for every Kontoor file."),
        ui.listChips, h("div", { className: "exc-add" }, ui.listAdd, ui.listButton), ui.listStatus));
  }

  /** The boxes: one per exception style (and CRD) of this order. */
  function drawColours(view) {
    const { styles, ui } = view.steps;
    const twice = new Set(styles.map((row) => row.s.style).filter((style, i, all) => all.indexOf(style) !== i));
    ui.colourGrid.replaceChildren(...styles.flatMap((row, k) => {
      if (!row.s.needs_colour) return [];
      const codes = Array.isArray(row.s.colour_codes) ? row.s.colour_codes : [];
      const about = [twice.has(row.s.style) ? `CRD ${row.s.delivery_date}` : "", codes.length ? `PO colour ${codes.join(", ")}` : ""]
        .filter(Boolean).join(" · ");
      return [h("label", { className: "colour-item" },
        h("span", { className: "colour-style" }, row.s.style, about ? h("span", { className: "colour-about" }, about) : null),
        h("input", { type: "text", className: "input colour-input", maxlength: "100", autocomplete: "off", spellcheck: "false",
          placeholder: "Fabric / colour pattern", "data-k": k, value: row.s.colour || "" }))];
    }));
    updateColours(view);
  }

  function updateColours(view) {
    const { styles, ui } = view.steps;
    const wanted = styles.filter((row) => row.s.needs_colour).length;
    const typed = typedColours(view);
    ui.colourNone.hidden = wanted > 0;
    ui.colourGrid.hidden = !wanted;
    ui.colourCount.textContent = wanted ? `${nf.format(typed)} of ${nf.format(wanted)} typed` : "";
    ui.colourCount.classList.toggle("is-done", wanted > 0 && typed === wanted);
  }

  /** The colour of a style, in its order lines too (null: not typed). */
  function setColour(view, row, text) {
    const colour = String(text || "").replace(/\s+/g, " ").trim() || null;
    if (row.s.colour === colour) return;
    row.s.colour = colour;
    view.steps.edited = true;
    for (const i of row.lines) view.orders[i].colour = colour;
    view.version += 1;
    view.search = null;                         // the filter box finds colours too
    if (view.colFilters.has("colour") || view.query) {
      applyFilter(view);
    } else {
      const cell = 1 + view.cols.findIndex((c) => c.key === "colour");
      for (const i of row.lines) if (view.rowEls.has(i)) setCell(view.rowEls.get(i).children[cell], colour);
    }
    refreshJson(view);
    updateColours(view);
    updateEpicomsUi(view);
    // an order that was sent before: its changes are counted again, once the typing stops
    const ep = view.epicoms;
    clearTimeout(view.steps.timer);
    if (ep.sent || (ep.check && isObject(ep.check.previous))) {
      view.steps.timer = setTimeout(() => { if (ep.state !== "sending") checkEpicoms(view); }, 700);
    }
  }

  // ---- the list of exception styles (kept on the server)

  const styleKey = (style) => String(style || "").replace(/\s+/g, "").toUpperCase();

  async function loadExceptions(view) {
    let res = null;
    try { res = await getJson(API.kontoorExceptions); } catch (e) { res = null; }
    if (state.view !== view) return;
    if (res && res.ok && isObject(res.data) && Array.isArray(res.data.styles)) takeExceptions(view, res.data);
    else {
      view.steps.ui.listStatus.textContent = res && isObject(res.data) && isObject(res.data.error) ? String(res.data.error.message)
        : "The list could not be loaded: the portal server did not answer.";
      view.steps.ui.listButton.disabled = true;
    }
  }

  function takeExceptions(view, data) {
    const { ui } = view.steps;
    view.steps.list = data.styles.map(String);
    const known = view.steps.list.length;
    const expected = Number(data.expected) || 0;
    ui.listSummary.textContent = `Exception styles (${nf.format(known)}${expected > known ? ` of ${nf.format(expected)} known` : ""})`;
    ui.listChips.replaceChildren(...view.steps.list.map((style) => h("span", { className: "exc-item" }, style,
      h("button", { type: "button", className: "exc-remove", title: `Take ${style} out of the list`, "aria-label": `Take ${style} out of the list`,
        onclick: () => removeException(view, style) }, "×"))));
  }

  /** Take a style out of the list. Asks first: the list counts for everybody, and a typed colour is lost. */
  function removeException(view, style) {
    const typed = view.steps.styles.filter((row) => styleKey(row.s.style) === styleKey(style) && row.s.needs_colour && row.s.colour)
      .map((row) => `“${row.s.colour}”`);
    if (!window.confirm(`Take ${style} out of the exception styles? Its colour is then the style number, in every Kontoor file read `
      + `from now on.${typed.length ? ` The colour typed for it here (${typed.join(", ")}) is lost.` : ""}`)) return;
    saveExceptions(view, (list) => list.filter((other) => styleKey(other) !== styleKey(style)),
      `${style} is out of the list: its colour is the style number.`);
  }

  function addException(view) {
    const { list, ui } = view.steps;
    const style = styleKey(ui.listAdd.value).replace(/^10(?=.)/, "");           // as the server keeps it: without the "10"
    if (!list || !style) { ui.listAdd.focus(); return; }
    if (list.some((other) => styleKey(other) === style)) { ui.listStatus.textContent = `${style} is in the list already.`; return; }
    saveExceptions(view, (now) => [...now, style], `${style} is in the list: type its colour.`);
  }

  /** Change the list on the server: ``change`` gives the new list from the one kept there now (somebody else may have
      changed it since it was loaded). The styles of this order follow: one that is new in the list needs a colour, one that
      left it has its style number as colour. */
  async function saveExceptions(view, change, message) {
    const { steps } = view;
    if (steps.listBusy) return;
    steps.listBusy = true;
    let now = null;
    try { now = await getJson(API.kontoorExceptions); } catch (e) { now = null; }
    const res = now && now.ok && isObject(now.data) && Array.isArray(now.data.styles)
      ? await postJson(API.kontoorExceptions, { styles: change(now.data.styles.map(String)) }, FETCH_TIMEOUT_MS)
      : { ok: false, error: { message: "The list was not changed: the portal server did not answer. Try again." } };
    steps.listBusy = false;
    if (state.view !== view) return;
    if (!res.ok || !isObject(res.data) || !Array.isArray(res.data.styles)) {
      steps.ui.listStatus.textContent = res.error ? res.error.message : "The answer of the portal server could not be read.";
      return;
    }
    takeExceptions(view, res.data);
    const listed = new Set(steps.list.map(styleKey));
    let here = false;
    for (const row of steps.styles) {
      const needs = listed.has(styleKey(row.s.style));
      if (needs === Boolean(row.s.needs_colour)) continue;
      here = true;
      row.s.needs_colour = needs;
      setColour(view, row, needs ? null : row.s.style);
    }
    steps.ui.listAdd.value = "";
    steps.ui.listStatus.textContent = here ? message : message.replace(/:.*$/, " (it is not in this order).");
    drawColours(view);
  }

  // ---- what differs from the master, and the POs that were not used

  const stepsTable = (heads, rows) => h("div", { className: "steps-wrap" }, h("table", { className: "steps-table" },
    h("thead", {}, h("tr", {}, heads.map(([label, num]) => h("th", { scope: "col", className: num ? "num" : null }, label)))),
    h("tbody", {}, rows.map((cells) => h("tr", {}, cells.map((value, k) => h("td", { className: heads[k][1] ? "num" : null }, value)))))));

  function masterPart(view) {
    const rows = view.steps.styles.map((row) => row.s).filter((s) => Number(s.sizes) > 0 && s.difference);
    if (!rows.length) return null;
    return h("div", { className: "steps-part" }, h("h3", {}, "Different from the master",
      h("span", { className: "steps-count" }, plural(rows.length, "style", "styles"))),
    h("p", { className: "steps-sub" }, "The PO quantities are used. A difference is normal; look at it all the same."),
    stepsTable([["Style"], ["CRD"], ["Master", true], ["POs", true], ["Difference", true]], rows.map((s) => [s.style, s.delivery_date,
      fmtValue(s.master_quantity), fmtValue(s.quantity), h("strong", {}, fmtDiff(s.difference))])));
  }

  function notUsedPart(report) {
    const items = (Array.isArray(report.not_used) ? report.not_used : []).filter(isObject);
    if (!items.length) return null;
    const done = items.filter((item) => item.reason === "OTHER_ORDER").length;       // (in the order of another month already)
    return h("div", { className: "steps-part" }, h("h3", {}, "POs not used",
      h("span", { className: `steps-count${done < items.length ? " is-warn" : ""}` }, done < items.length
        ? `${nf.format(items.length - done)} to check by hand` : "nothing to do")),
    stepsTable([["PO"], ["Style"], ["CRD"], ["Units", true], ["Why"]], items.slice(0, MAX_PROBLEMS).map((item) => [fmtValue(item.po),
      fmtValue(item.style), fmtValue(item.delivery_date), fmtValue(item.quantity), h("span", { className: "steps-why" }, fmtValue(item.message))])),
    items.length > MAX_PROBLEMS ? h("p", { className: "steps-sub" }, `${nf.format(items.length - MAX_PROBLEMS)} more: see the JSON`) : null);
  }

  // ---------------------------------------------------------------- Epicoms: send, versions and changes
  // "Send to Epicoms" sends the page's JSON (the order lines with their file numbers; a PASS result only). An order sent
  // before is a new version when it is uploaded again: the server knows it by the customer and the styles and orders
  // (a style with its PO or order plan number). The card "Epicoms" above the lines says which version this upload is;
  // the tab "Changes" lists what differs from the version sent last (a quantity changed, a line added or removed), and
  // the lines that are the same as then get back the file numbers they had (Walmart: their delivery dates too).
  // Epicoms itself is not connected yet ("Test mode"): the server keeps what is sent. POST /api/epicoms/check, /send.
  // Kontoor: the server says on top of which version the file was read (based_on); when another one was sent since, the
  // file must be read again (Run again). A style that got its sizes, or another colour, is one change.

  const CHANGE_KINDS = [["changed", "Quantity changed"], ["added", "Added"], ["removed", "Removed"]];
  const STEP_KINDS = [["sized", "Sizes filled in"], ["coloured", "Colour changed"]];      // Kontoor: these too
  const CHANGE_LABELS = { __proto__: null, changed: "Changed", added: "Added", removed: "Removed", sized: "Sizes filled in",
    coloured: "Colour changed" };
  const changeCount = (s) => (s.changed || 0) + (s.added || 0) + (s.removed || 0) + (s.sized || 0) + (s.coloured || 0);
  const whenFmt = new Intl.DateTimeFormat("en-GB", { day: "numeric", month: "short", year: "numeric", hour: "2-digit",
    minute: "2-digit" });
  const fmtWhen = (iso) => { const t = Date.parse(iso); return Number.isFinite(t) ? whenFmt.format(t) : String(iso || "—"); };
  const fmtDiff = (n) => (typeof n !== "number" ? fmtValue(n) : n > 0 ? `+${nf.format(n)}` : n < 0 ? `−${nf.format(-n)}` : "0");

  function newEpicoms() {
    return { state: "idle", ticket: 0, check: null, error: null, sendError: null, conflict: false, sent: null,
      changes: [], lineChange: new Map(), changeCols: [], changesFilled: -1, changesFilter: "all", changesDrawn: 0,
      ui: null };
  }

  /** POST JSON; resolves {ok, status, data, error} (error: {code, message, hint} when not ok). Never throws. */
  async function postJson(url, body, timeoutMs) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), timeoutMs);
    try {
      const res = await fetch(url, { method: "POST", cache: "no-store", signal: ctrl.signal, body: JSON.stringify(body),
        headers: { "Content-Type": "application/json", Accept: "application/json" } });
      const data = await res.json().catch(() => null);
      if (res.ok) return { ok: true, status: res.status, data, error: null };
      const e = isObject(data) && isObject(data.error) ? data.error : null;
      return { ok: false, status: res.status, data, error: e
        ? { code: String(e.code || "ERROR"), message: String(e.message || "The portal server refused it."), hint: e.hint ? String(e.hint) : "" }
        : { code: "UNEXPECTED_RESPONSE", message: `Unexpected response from the portal server (HTTP ${res.status}).`, hint: "Try again." } };
    } catch (e) {
      const timedOut = Boolean(e && e.name === "AbortError");
      return { ok: false, status: 0, data: null, error: { code: timedOut ? "TIMEOUT" : "NETWORK_ERROR",
        message: timedOut ? "The portal server took too long to answer." : "The portal server did not answer.",
        hint: "Check that the portal server is running, then try again." } };
    } finally {
      clearTimeout(timer);
    }
  }

  /** The card above the order lines: the version of this upload, the changes since the version sent last, and
      Send to Epicoms. */
  function epicomsCard(view) {
    const ep = view.epicoms;
    const ui = {};
    ep.ui = ui;
    ui.badge = h("span", { className: "ep-version", hidden: true });
    ui.mode = h("span", { className: "ep-mode", hidden: true,
      title: "Epicoms is not connected yet: what is sent is kept on the portal server" }, "Test mode");
    ui.info = h("p", { className: "ep-info" });
    ui.chips = h("div", { className: "ep-chips", hidden: true });
    ui.status = h("p", { className: "ep-status", role: "status" });
    ui.recheck = h("button", { type: "button", className: "btn", hidden: true, onclick: () => {
      if (!(view.steps && ep.conflict)) checkEpicoms(view);
      else if (!state.busy && confirmDiscard()) run();            // (Kontoor) read again, on top of the version sent last
    } }, "Check again");
    ui.send = h("button", { type: "button", className: "btn btn-primary ep-send", disabled: true, onkeydown: noRepeat,
      onclick: (e) => { if (e.detail < 2) sendToEpicoms(view); } }, "Send to Epicoms");
    ui.note = h("p", { className: "ep-note", hidden: true }, "Test mode: Epicoms is not connected yet, so what is sent is "
      + "kept on the portal server. Upload the same order again to see its next version and what changed.");
    const card = h("section", { className: "card epicoms", "aria-labelledby": "ep-title" },
      h("div", { className: "ep-head" }, h("h2", { id: "ep-title" }, "Epicoms"), ui.badge, ui.mode),
      ui.info, ui.chips,
      h("div", { className: "ep-foot" }, ui.status, h("div", { className: "ep-actions" }, ui.recheck, ui.send)),
      ui.note);
    updateEpicomsUi(view);
    return card;
  }

  /** Ask the server whether this order was sent before: the version this upload becomes, and what changed. */
  async function checkEpicoms(view) {
    const ep = view.epicoms;
    if (!ep.ui || state.view !== view) return;
    const ticket = ++ep.ticket;                  // a newer check (Check again) makes this one's answer stale
    Object.assign(ep, { state: "checking", error: null, sendError: null, conflict: false });
    updateEpicomsUi(view);
    const report = exportReport(view);
    const res = await postJson(API.epicomsCheck, { customer: report.customer, account: report.account ?? null,
      orders: report.orders, ...(view.steps ? { based_on: report.based_on, tab: report.tab, title: report.title } : {}) },
    EPICOMS_TIMEOUT_MS);
    if (state.view !== view || ticket !== ep.ticket) return;
    if (res.ok && isObject(res.data) && Number.isInteger(res.data.version) && res.data.version >= 1) {
      Object.assign(ep, { state: "ready", check: res.data, sent: null });
      applyCheck(view);
    } else {
      ep.state = "error";
      ep.error = res.error || { code: "UNEXPECTED_RESPONSE", message: "The answer of the portal server could not be read.", hint: "" };
      ep.conflict = res.status === 409;
    }
    updateEpicomsUi(view);
  }

  /** The check's answer: the changes per line (the marks in the table), the file numbers given back, the tab. */
  function applyCheck(view) {
    const ep = view.epicoms;
    const data = ep.check;
    ep.changes = Array.isArray(data.changes) ? data.changes.filter((c) => isObject(c) && CHANGE_LABELS[c.change]) : [];
    ep.lineChange = new Map();
    for (const c of ep.changes) {
      for (const i of Array.isArray(c.lines) ? c.lines : []) {
        if (!Number.isInteger(i) || i < 0 || i >= view.orders.length) continue;
        if (c.change !== "coloured" || !ep.lineChange.has(i)) ep.lineChange.set(i, c);      // (its sizes say more)
      }
    }
    ep.changesFilled = -1;
    // (Kontoor checks again when a colour is typed: a file number that was taken off since then is not given back)
    if (isObject(data.previous) && !(view.steps && view.steps.carried)) carryOver(view, data.carry, data.previous.version);
    if (view.steps) view.steps.carried = true;
    for (const [i, tr] of view.rowEls) markRow(view, tr, i);
    updateChangesTab(view);
  }

  /** The lines that are the same as in the version sent last get back what they had then: their file number, and
      (Walmart) the delivery date worked out on the page. Only empty ones are filled. Not "unsaved": it was sent. */
  function carryOver(view, carry, version) {
    if (!Array.isArray(carry) || !view.ui.status) return;
    const clean = !hasUnsaved(view);
    let files = 0;
    let dates = 0;
    const count = Math.min(carry.length, view.orders.length);
    for (let i = 0; i < count; i += 1) {
      const had = carry[i];
      if (!isObject(had)) continue;
      if (!view.fileNo[i] && typeof had.file_no === "string" && had.file_no.trim()) {
        view.fileNo[i] = had.file_no.trim();
        files += 1;
      }
      if (view.daysGap && !deliveryOf(view, i) && isIsoDate(had.delivery_date)) {
        setDelivery(view, i, had.delivery_date);
        dates += 1;
      }
    }
    if (!files && !dates) return;
    const what = [files ? `the file numbers of ${plural(files, "line", "lines")}` : "",
      dates ? `the delivery dates of ${plural(dates, "line", "lines")}` : ""].filter(Boolean).join(" and ");
    changedFileNumbers(view, `Given back from version ${version}: ${what} (the same ${view.steps ? "styles" : "lines"} as then).`, false);
    if (clean) view.savedVersion = view.version;
  }

  /** A line changed or added since the version sent last: a coloured bar at the start of its row, and a tooltip. */
  function markRow(view, tr, index) {
    const ep = view.epicoms;
    const c = ep.lineChange.get(index);
    tr.classList.toggle("is-changed", Boolean(c && (c.change === "changed" || c.change === "coloured")));
    tr.classList.toggle("is-added", Boolean(c && (c.change === "added" || c.change === "sized")));
    const cell = tr.firstChild;
    if (!c) {
      cell.removeAttribute("title");
      return;
    }
    const v = ep.check && isObject(ep.check.previous) ? ep.check.previous.version : "";
    cell.title = c.change === "added" ? `Added since version ${v}`
      : c.change === "sized" ? `Sizes filled in since version ${v}: the style had ${fmtValue(c.quantity_before)} without sizes, `
        + `now ${fmtValue(c.quantity_after)}`
      : c.change === "coloured" ? `Colour changed since version ${v}: ${fmtValue(c.colour_before)} → ${fmtValue(c.colour_after)}`
      : `Quantity changed since version ${v}: ${fmtValue(c.quantity_before)} → ${fmtValue(c.quantity_after)}`;
  }

  /** The card: version, what the server said, the changes in short, Send to Epicoms and its status line. */
  function updateEpicomsUi(view) {
    const ep = view.epicoms;
    const ui = ep && ep.ui;
    if (!ui) return;
    const data = ep.check;
    const previous = data && isObject(data.previous) ? data.previous : null;
    const testMode = Boolean(data && data.mode === "test");
    ui.mode.hidden = !testMode;
    ui.note.hidden = !testMode;
    const version = ep.sent ? ep.sent.version : data ? data.version : 0;
    ui.badge.hidden = !version;
    ui.badge.textContent = version ? `Version ${version}` : "";
    ui.badge.classList.toggle("is-new", version === 1);

    if (ep.state === "checking") {
      ui.info.textContent = "Checking whether this order was sent to Epicoms before…";
    } else if (!data) {
      ui.info.textContent = ep.state === "error" ? "Not known yet whether this order was sent to Epicoms before." : "";
    } else if (previous) {
      ui.info.replaceChildren("This order was sent before: ", h("strong", {}, `version ${previous.version}`),
        ` on ${fmtWhen(previous.sent_at)}${previous.file ? ` (${previous.file})` : ""} · ${data.so_id || ""}`);
    } else {
      ui.info.textContent = "A new sales order: nothing of it was sent to Epicoms yet.";
    }

    const s = previous && isObject(data.summary) ? data.summary : null;
    ui.chips.hidden = !s;
    if (s) {
      const chip = (kind, text) => h("span", { className: `chg chg-${kind}` }, text);
      const any = changeCount(s);
      // (replaceChildren neither flattens a list nor skips null: both are written as text)
      ui.chips.replaceChildren(...[h("span", { className: "ep-chips-label" }, `Since version ${previous.version}:`),
        ...(any ? [s.sized ? chip("sized", `${plural(s.sized, "style", "styles")} got sizes`) : null,
          s.coloured ? chip("coloured", `${plural(s.coloured, "colour", "colours")} changed`) : null,
          s.changed ? chip("changed", `${nf.format(s.changed)} quantity changed`) : null,
          s.added ? chip("added", `${nf.format(s.added)} added`) : null,
          s.removed ? chip("removed", `${nf.format(s.removed)} removed`) : null] : [chip("same", "No changes")]),
        h("span", { className: "ep-units" }, `Units ${fmtValue(s.quantity_before)} → ${fmtValue(s.quantity_after)}`
          + (s.difference ? ` (${fmtDiff(s.difference)})` : "")),
        any ? h("button", { type: "button", className: "link-btn", onclick: () => showChanges(view) }, "See the changes") : null]
        .filter(Boolean));
    }

    const pass = String(view.report.status || "") === "PASS";
    const sentNow = Boolean(ep.sent && ep.sent.atVersion === view.version);
    const target = ep.sent ? ep.sent.version + 1 : data ? data.version : 0;
    // after a failed check, or a send refused because the order was sent meanwhile, the version is not known: Check
    // again first (it compares the lines with the newest version)
    const why = !view.orders.length ? "There are no order lines to send."
      : !pass ? "Only a PASS result can be sent to Epicoms."
        : ep.state === "checking" ? "Checking first whether this order was sent before…"
          : !data || ep.state === "error" || ep.conflict ? `Press ${view.steps && ep.conflict ? "Run" : "Check"} again first.` : "";
    ui.send.disabled = Boolean(why) || ep.state === "checking" || ep.state === "sending" || sentNow;
    ui.send.textContent = ep.state === "sending" ? "Sending…" : sentNow ? "Sent ✓"
      : ep.sent ? `Send again (version ${target})` : "Send to Epicoms";
    ui.send.title = why || (sentNow ? `Sent as version ${ep.sent.version}`
      : `Send the ${plural(view.orders.length, "order line", "order lines")} to Epicoms as version ${target}`);
    ui.recheck.hidden = !(ep.state === "error" || ep.conflict);
    ui.recheck.textContent = view.steps && ep.conflict ? "Run again" : "Check again";

    ui.status.className = "ep-status";
    const problem = ep.state === "error" ? ep.error : ep.sendError;
    if (problem) {
      ui.status.classList.add("is-error");
      ui.status.replaceChildren(h("span", { className: "badge" }, problem.code), " ", problem.message,
        problem.hint ? h("span", { className: "assign-hint" }, problem.hint) : "");
    } else if (ep.state === "sending") {
      ui.status.textContent = `Sending to Epicoms as version ${target}…`;
    } else if (ep.sent) {
      ui.status.classList.add(sentNow ? "is-done" : "is-warn");
      ui.status.textContent = `Sent to Epicoms as version ${ep.sent.version} on ${fmtWhen(ep.sent.sent_at)} (${ep.sent.so_id}).`
        + (sentNow ? "" : ` The file numbers${view.steps ? " or colours" : ""} were changed after that: Send again sends them as version ${target}.`);
    } else if (!pass && view.orders.length) {
      ui.status.classList.add("is-warn");
      ui.status.textContent = "Only a PASS result can be sent to Epicoms: check the problems above.";
    } else if (data) {
      const total = view.orders.length;
      ui.status.textContent = view.assigned === total ? `Every line has a file number (${plural(total, "line", "lines")}).`
        : `${nf.format(view.assigned)} of ${plural(total, "line", "lines")} ${total === 1 ? "has" : "have"} a file number.`;
    } else {
      ui.status.textContent = "";
    }
  }

  /** Send to Epicoms (asks first when lines have no file number, or nothing changed since the version sent last). */
  async function sendToEpicoms(view) {
    const ep = view.epicoms;
    if (state.view !== view || !ep.check || ep.state === "sending" || ep.state === "checking") return;
    if ((ep.sent && ep.sent.atVersion === view.version) || String(view.report.status || "") !== "PASS" || !view.orders.length) return;
    const target = ep.sent ? { so_id: ep.sent.so_id, version: ep.sent.version + 1 }
      : { so_id: ep.check.so_id || null, version: ep.check.version };
    const missing = view.orders.length - view.assigned;
    let noDate = 0;
    if (view.daysGap) view.orders.forEach((_, i) => { if (!deliveryOf(view, i)) noDate += 1; });
    const s = ep.check.summary;
    const asks = [];
    if (styleShown() && styleWaiting()) {
      asks.push(`The style no. typed above (${styleWaiting()}) is not used yet: these lines are style ${styleShown()}.`);
    }
    if (missing) asks.push(`${plural(missing, "line has", "lines have")} no file number yet.`);
    if (noDate) asks.push(`${plural(noDate, "line has", "lines have")} no delivery date yet.`);
    const colours = view.steps ? view.steps.styles.filter((row) => row.s.needs_colour && !row.s.colour).length : 0;
    if (colours) asks.push(`${plural(colours, "style has", "styles have")} no colour yet (“Colours to type in”).`);
    if (!ep.sent && isObject(ep.check.previous) && isObject(s) && !changeCount(s)) {
      asks.push(`Nothing changed since version ${ep.check.previous.version}.`);
    }
    if (asks.length && !window.confirm(`${asks.join(" ")}\n\nSend to Epicoms as version ${target.version} anyway?`)) return;
    if (state.view !== view) return;
    const atVersion = view.version;
    const report = exportReport(view);
    Object.assign(ep, { state: "sending", sendError: null, conflict: false });
    updateEpicomsUi(view);
    const res = await postJson(API.epicomsSend, { so_id: target.so_id, version: target.version, report }, EPICOMS_TIMEOUT_MS);
    if (state.view !== view) return;
    ep.state = "ready";
    if (res.ok && isObject(res.data) && res.data.status === "SENT" && Number.isInteger(res.data.version)) {
      ep.sent = { ...res.data, atVersion };
      if (view.steps) {                                // what is sent next (Send again) is on top of this version
        view.report.based_on = { so_id: res.data.so_id, version: res.data.version };
        view.jsonVersion = -1;
        refreshJson(view);
      }
      if (view.version === atVersion) view.savedVersion = atVersion;   // sent: nothing is lost when the page is left
    } else {
      ep.sendError = res.error || { code: "UNEXPECTED_RESPONSE", message: "The answer of the portal server could not be read.", hint: "" };
      ep.conflict = res.status === 409;
    }
    updateEpicomsUi(view);
  }

  // ---- the Changes tab: what differs from the version sent last

  function changesView(view) {
    const ui = view.ui;
    ui.changesNote = h("p", { className: "changes-note" });
    ui.changesSeg = h("div", { className: "seg seg-sm", role: "radiogroup", "aria-label": "Changes to show" });
    ui.changesSeg.addEventListener("change", (e) => {
      if (e.target.name !== "show-changes") return;
      view.epicoms.changesFilter = e.target.value;
      drawChanges(view, true);
    });
    ui.changesCaption = h("span", { className: "caption", "aria-live": "polite" });
    ui.changesHead = h("tr");
    ui.changesBody = h("tbody");
    ui.changesEmpty = h("p", { className: "table-empty", hidden: true });
    ui.changesMore = h("button", { type: "button", className: "btn more", hidden: true, onclick: () => drawChanges(view, false) });
    ui.changesWrap = h("div", { className: "table-wrap", tabindex: "0", role: "region", "aria-label": "Changes" },
      h("table", { className: "grid changes-grid" }, h("thead", {}, ui.changesHead), ui.changesBody), ui.changesEmpty);
    return [ui.changesNote, h("div", { className: "lines-tools" }, ui.changesSeg, ui.changesCaption), ui.changesWrap, ui.changesMore];
  }

  /** The Changes tab is there when this order was sent before: "Changes since v1 (6)". */
  function updateChangesTab(view) {
    const ui = view.ui;
    if (!ui.changesTab) return;
    const data = view.epicoms.check;
    const previous = data && isObject(data.previous) ? data.previous : null;
    const selected = ui.changesTab.getAttribute("aria-selected") === "true";
    ui.changesTab.hidden = !previous;
    if (!previous) {
      if (selected) ui.selectTab(ui.tabIndex.lines, false);
      return;
    }
    ui.changesTab.textContent = `Changes since v${previous.version} (${nf.format(view.epicoms.changes.length)})`;
    if (selected) fillChanges(view);
  }

  function showChanges(view) {
    const ui = view.ui;
    if (!ui.changesTab || ui.changesTab.hidden) return;
    ui.selectTab(ui.tabIndex.changes, true);
    ui.tabList.scrollIntoView({ block: "start" });
  }

  /** Fill the tab (once per check answer): the note, the switch with its counts, the columns, the rows. */
  function fillChanges(view) {
    const ep = view.epicoms;
    const ui = view.ui;
    const data = ep.check;
    if (!data || !isObject(data.previous) || ep.changesFilled === ep.ticket) return;
    ep.changesFilled = ep.ticket;
    const previous = data.previous;
    const s = isObject(data.summary) ? data.summary : {};
    ui.changesNote.textContent = `Compared with version ${previous.version}, sent ${fmtWhen(previous.sent_at)}`
      + `${previous.file ? ` (${previous.file})` : ""}: ${plural(s.lines_before || 0, "line", "lines")} then, `
      + `${plural(s.lines_after || 0, "line", "lines")} now, ${nf.format(s.unchanged || 0)} of them the same.`;
    const counts = { all: ep.changes.length };
    const kinds = view.steps ? [...STEP_KINDS, ...CHANGE_KINDS] : CHANGE_KINDS;
    for (const [kind] of kinds) counts[kind] = ep.changes.filter((c) => c.change === kind).length;
    if (!counts[ep.changesFilter]) ep.changesFilter = "all";
    ui.changesSeg.replaceChildren(...[["all", "All changes"], ...kinds].map(([value, label]) =>
      h("label", { className: "seg-option" },
        h("input", { type: "radio", name: "show-changes", value, checked: value === ep.changesFilter }),
        h("span", {}, `${label} (${nf.format(counts[value])})`))));
    // the columns that tell a line apart (Walmart: its in-store date, not the delivery date worked out on the page)
    ep.changeCols = view.cols.filter((c) => !c.num && !(view.daysGap && c.key === "delivery_date"));
    ui.changesHead.replaceChildren(h("th", { scope: "col" }, "Change"), ...ep.changeCols.map((c) => h("th", { scope: "col" }, c.label)),
      h("th", { scope: "col", className: "num" }, `Version ${previous.version}`), h("th", { scope: "col", className: "num" }, "Now"),
      h("th", { scope: "col", className: "num" }, "Difference"));
    drawChanges(view, true);
  }

  function drawChanges(view, reset) {
    const ep = view.epicoms;
    const ui = view.ui;
    const data = ep.check;
    const list = ep.changesFilter === "all" ? ep.changes : ep.changes.filter((c) => c.change === ep.changesFilter);
    if (reset) {
      ui.changesWrap.scrollTop = 0;
      ep.changesDrawn = 0;
      ui.changesBody.replaceChildren();
    }
    const end = Math.min(list.length, ep.changesDrawn + PAGE_ROWS);
    const rows = document.createDocumentFragment();
    for (let k = ep.changesDrawn; k < end; k += 1) rows.append(changeRow(ep, list[k]));
    ui.changesBody.append(rows);
    ep.changesDrawn = end;
    const left = list.length - end;
    const moreHadFocus = document.activeElement === ui.changesMore;
    ui.changesMore.hidden = left <= 0;
    if (moreHadFocus && ui.changesMore.hidden) ui.changesWrap.focus();
    ui.changesMore.textContent = `Show ${nf.format(Math.min(PAGE_ROWS, left))} more`;
    ui.changesEmpty.hidden = list.length > 0;
    ui.changesEmpty.textContent = ep.changes.length ? "No change of this kind."
      : `No changes: every line and quantity is the same as in version ${data.previous.version}.`;
    const s = isObject(data.summary) ? data.summary : {};
    ui.changesCaption.textContent = `${plural(list.length, "change", "changes")} · units ${fmtValue(s.quantity_before)} → `
      + `${fmtValue(s.quantity_after)}${s.difference ? ` (${fmtDiff(s.difference)})` : ""}`;
  }

  function changeRow(ep, c) {
    const key = isObject(c.key) ? c.key : {};
    const tr = h("tr", { className: `chg-row-${c.change}` },
      h("td", {}, h("span", { className: `chg chg-${c.change}` }, CHANGE_LABELS[c.change])));
    for (const col of ep.changeCols) {
      // Kontoor: a style that got its sizes is one row ("8 sizes"), and so is one with another colour ("— → NAVY PLAID")
      const text = c.change === "sized" && col.key === "size" ? plural((c.lines || []).length, "size", "sizes")
        : c.change === "coloured" && col.key === "colour" ? `${fmtValue(c.colour_before)} → ${fmtValue(c.colour_after)}`
          : cellText(col, key);
      setCell(tr.appendChild(document.createElement("td")), text);
    }
    const diff = typeof c.difference === "number" ? c.difference : 0;
    tr.append(h("td", { className: "num" }, c.change === "added" ? h("span", { className: "none" }, "—") : fmtValue(c.quantity_before)),
      h("td", { className: "num" }, c.change === "removed" ? h("span", { className: "none" }, "—") : fmtValue(c.quantity_after)),
      h("td", { className: `num diff${diff > 0 ? " diff-up" : diff < 0 ? " diff-down" : ""}` }, fmtDiff(c.difference)));
    return tr;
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

  /** The JSON changed while its tab may be open (Kontoor's colours are typed above the tabs). */
  function refreshJson(view) {
    view.shownVersion = -1;
    const tabs = view.ui.tabList;
    if (tabs && tabs.children[view.ui.tabIndex.json].getAttribute("aria-selected") === "true") fillJson(view);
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
    let noDate = 0;
    if (view.daysGap) view.orders.forEach((_, i) => { if (!deliveryOf(view, i)) noDate += 1; });
    view.jsonNote.textContent = [
      missing ? `${plural(missing, "line has", "lines have")} no file number yet ("file_no": null).` : "",
      noDate ? `${plural(noDate, "line has", "lines have")} no delivery date yet ("delivery_date": null).` : "",
      missing || noDate ? "Assign them in the Order lines tab." : ""].filter(Boolean).join(" ");
    view.jsonNote.hidden = !(missing || noDate);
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
    saveBlob(new Blob([jsonText(view)], { type: "application/json" }), downloadName(reportFile(view), ".json"));
  }

  /** The order file's name (Uniqlo: its raw material file), for the names of the downloads. */
  function reportFile(view) {
    const files = isObject(view.report.files) ? view.report.files : {};
    return files.raw_material || view.report.file;
  }

  /** "{stem of the file}_orders{ext}" with only characters Windows accepts in a file name. */
  function downloadName(file, ext) {
    let stem = String(file || "").split(/[\\/]/).pop().replace(/\.[^.]*$/, "");
    stem = stem.replace(/[<>:"|?*\u0000-\u001f\u007f]/g, "_").replace(/[. ]+$/, "").trim().slice(0, 150);
    if (isHighSurrogate(stem.charCodeAt(stem.length - 1))) stem = stem.slice(0, -1);   // (not half an emoji)
    if (/^(con|prn|aux|nul|com\d|lpt\d)$/i.test(stem)) stem = `_${stem}`;
    return `${stem || "upload"}_orders${ext}`;
  }

  /** Give ``blob`` to the browser as a download named ``name``. */
  function saveBlob(blob, name) {
    const url = URL.createObjectURL(blob);
    const link = h("a", { href: url, download: name, hidden: true });
    document.body.append(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  }

  // ---------------------------------------------------------------- Excel download (the lines as an .xlsx file)
  // "Download Excel" gives the lines the table shows: all of them, not only the rows drawn on screen (the filter
  // box, the switch and the column filters count; with none, every line), in the table's columns with File no last.
  // The workbook is written here in the page (an .xlsx file is a zip of XML files): no server call, no library,
  // some 30 ms for 10,000 lines. A big sheet is made 5,000 rows at a time and packed by the browser's own
  // CompressionStream as it comes, so the page goes on answering meanwhile (the button shows how far it is). An empty
  // field stays an empty cell; a text stays a text (size "8", PO "87804"), a quantity a number, a "YYYY-MM-DD" date
  // an Excel date.

  const XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  const XLSX_MAX_ROWS = 1048576;               // rows in an Excel sheet, the heading row included
  const XLSX_MAX_TEXT = 32767;                 // characters in an Excel cell
  const XLSX_MAX_WIDTH = 60;                   // column width, in characters
  const XLSX_CHUNK_ROWS = 5000;                // rows made at a time; the page gets a turn in between
  const XLSX_PACK_FROM = 32 * 1024;            // a part of the file from this size on is deflated, a smaller one stored
  const EXCEL_BUSY_LINES = 20000;              // from this many lines on the button shows how far the file is
  const EXCEL_DAY0 = Date.UTC(1899, 11, 30);   // Excel's day 0 (right for every date from 1900-03-01 on)
  const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
  const rel = (id, type, target) => `<Relationship Id="${id}" Type="${NS_REL}/${type}" Target="${target}"/>`;
  const XLSX_TYPES = `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    + '<Default Extension="xml" ContentType="application/xml"/>'
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    + '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
    + "</Types>";
  const XLSX_RELS = `${XML_HEAD}<Relationships xmlns="${NS_PKG}">${rel("rId1", "officeDocument", "xl/workbook.xml")}</Relationships>`;
  const XLSX_BOOK_RELS = `${XML_HEAD}<Relationships xmlns="${NS_PKG}">${rel("rId1", "worksheet", "worksheets/sheet1.xml")}`
    + `${rel("rId2", "styles", "styles.xml")}${rel("rId3", "sharedStrings", "sharedStrings.xml")}</Relationships>`;
  // cell styles (s=): 0 plain, 1 heading (bold, light fill, line below), 2 number #,##0, 3 date yyyy-mm-dd,
  // 4 whole number written out (a long number outside Quantity is not shown as 1.23457E+11)
  const XLSX_STYLES = `${XML_HEAD}<styleSheet xmlns="${NS_MAIN}">`
    + '<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>'
    + '<fonts count="2"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font>'
    + '<font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>'
    + '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
    + '<fill><patternFill patternType="solid"><fgColor rgb="FFEEF2F8"/><bgColor indexed="64"/></patternFill></fill></fills>'
    + '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>'
    + '<border><left/><right/><top/><bottom style="thin"><color rgb="FFC5CCD9"/></bottom><diagonal/></border></borders>'
    + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    + '<cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    + '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>'
    + '<xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    + '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    + '<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
    + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  const utf8 = new TextEncoder();

  /** Download Excel was pressed (``e``: the click): the lines the table shows, as an Excel file. */
  async function downloadExcel(view, e) {
    // a click made while the page was busy with the file before (and handled only after it) makes no other one
    if (state.view !== view || view.excelBusy || (e && e.timeStamp < (view.excelDone || 0))) return;
    if (view.ui.filter.value.trim() !== view.query) applyFilterBox(view);   // a text typed just before counts
    const indexes = view.matches;                // null: every line
    const count = indexes ? indexes.length : view.orders.length;
    if (!count) return;
    const ui = view.ui;
    const big = count >= EXCEL_BUSY_LINES;
    view.excelBusy = true;                       // (the button is not disabled meanwhile: it would lose the focus)
    ui.excelStatus.textContent = "";
    if (big) {                                   // the button says how far the file is, at its own width
      ui.excel.style.minWidth = `${ui.excel.offsetWidth}px`;
      ui.excel.setAttribute("aria-busy", "true");
      ui.excelLabel.textContent = "Preparing… 0%";
    }
    try {
      // the lines are read at once, as they are at the click; making the file of them takes a moment more
      const blob = await xlsxBlob(linesSheet(view, indexes),
        big ? (done) => { ui.excelLabel.textContent = `Preparing… ${Math.floor(done * 100)}%`; } : null);
      saveBlob(blob, downloadName(reportFile(view), ".xlsx"));
    } catch (err) {
      ui.excelStatus.textContent = `The Excel file could not be made: ${(err && err.message) || err}`;
    } finally {
      view.excelBusy = false;
      view.excelDone = performance.now();
      if (big) {
        ui.excel.style.minWidth = "";
        ui.excel.removeAttribute("aria-busy");
        ui.excelLabel.textContent = "Download Excel";
      }
    }
  }

  /** The Download Excel button: off when the filters show no line; its tooltip says which lines it gives. */
  function updateExcelUi(view) {
    const { excel, excelStatus } = view.ui;
    if (!excel) return;
    const total = view.matches ? view.matches.length : view.orders.length;
    excel.disabled = total === 0;
    excel.title = !total ? "No line to download: the filters show none"
      : view.matches ? `Download the ${plural(total, "line", "lines")} that the filters show (of ${nf.format(view.orders.length)}) as an Excel file`
        : `Download the ${plural(total, "order line", "order lines")} as an Excel file`;
    excelStatus.textContent = "";                // an error of an earlier press was about other lines
  }

  /** The sheet of the lines ``indexes`` (null: every line), in the table's columns and File no. Each field is
      taken as the JSON has it (empty: null or ""), only Source as the table writes it ("Store IS"). The values are
      copied at once: what changes while the file is made (file numbers, a filter) does not get into it. */
  function linesSheet(view, indexes) {
    const cols = [...view.cols, FILE_COL];
    const columns = cols.map((col) => ({ label: col.label, kind: col.num ? "num" : /_date$/.test(col.key) ? "date" : "text" }));
    const count = indexes ? indexes.length : view.orders.length;
    const rows = new Array(count);
    for (let r = 0; r < count; r += 1) {
      const i = indexes ? indexes[r] : r;
      const order = isObject(view.orders[i]) ? view.orders[i] : {};
      rows[r] = cols.map((col) => {
        if (col.file) return view.fileNo[i];
        const v = order[col.key];
        return col.display && v != null && v !== "" ? col.display(v) : v;
      });
    }
    return { name: "Order lines", columns, rows };
  }

  /** An Excel workbook (.xlsx) of one sheet: the heading row (bold, frozen, with Excel's filter buttons), then
      ``rows`` (arrays of values, one per column). A text goes into the shared strings; a number stays a number
      (#,##0 in a "num" column); a real "YYYY-MM-DD" date in a "date" column becomes an Excel date; null, undefined
      and "" leave the cell empty. Each column is as wide as its longest value. A big sheet is made a part at a time,
      with a turn for the page in between; ``progress`` (if given) then hears how far it is (0 to 1). */
  async function xlsxBlob({ name, columns, rows }, progress) {
    if (rows.length >= XLSX_MAX_ROWS) {
      throw new Error(`${plural(rows.length, "line", "lines")} do not fit in one Excel sheet (at most ${nf.format(XLSX_MAX_ROWS - 1)}).`);
    }
    const letters = columns.map((_, c) => columnLetters(c));
    const range = `A1:${letters[letters.length - 1]}${rows.length + 1}`;
    // the column widths come first in the sheet, before the rows: one quick look at every value
    const widths = columns.map((col) => col.label.length + 5);   // a bold heading and its filter button
    for (const values of rows) {
      for (let c = 0; c < columns.length; c += 1) {
        const width = shownLength(values[c], columns[c].kind) + 2;
        if (width > widths[c]) widths[c] = width;
      }
    }
    const strings = new Map();                   // the shared strings: text -> its number
    let textCells = 0;
    const text = (s) => {
      textCells += 1;
      let n = strings.get(s);
      if (n === undefined) { n = strings.size; strings.set(s, n); }
      return n;
    };
    const days = new Map();                      // date text -> its Excel day number (null: not a date Excel has)
    const sheet = zipPart("xl/worksheets/sheet1.xml");
    await sheet.add(`${XML_HEAD}<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}"><dimension ref="${range}"/>`
      + '<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
      + '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
      + `<cols>${widths.map((w, c) => `<col min="${c + 1}" max="${c + 1}" width="${Math.min(w, XLSX_MAX_WIDTH)}" customWidth="1"/>`).join("")}</cols>`
      + `<sheetData><row r="1">${columns.map((col, c) => `<c r="${letters[c]}1" s="1" t="s"><v>${text(col.label)}</v></c>`).join("")}</row>`);
    for (let start = 0; start < rows.length; start += XLSX_CHUNK_ROWS) {
      if (start) {                               // a big sheet: the page draws and answers before the next part
        if (progress) progress(start / rows.length);
        await nextTurn();
      }
      const end = Math.min(rows.length, start + XLSX_CHUNK_ROWS);
      let xml = "";
      for (let r = start; r < end; r += 1) {
        const n = r + 2;
        const values = rows[r];
        xml += `<row r="${n}">`;
        for (let c = 0; c < columns.length; c += 1) {
          const v = values[c];
          if (v == null || v === "") continue;   // an empty field: no cell
          const ref = letters[c] + n;
          if (typeof v === "number" && Number.isFinite(v)) {
            const style = !Number.isInteger(v) ? "" : columns[c].kind === "num" ? ' s="2"' : ' s="4"';
            xml += `<c r="${ref}"${style}><v>${v}</v></c>`;
          } else if (typeof v === "boolean") {
            xml += `<c r="${ref}" t="b"><v>${v ? 1 : 0}</v></c>`;
          } else {
            const s = typeof v === "object" ? JSON.stringify(v) : String(v);
            const day = columns[c].kind === "date" ? excelDay(s, days) : null;
            xml += day !== null ? `<c r="${ref}" s="3"><v>${day}</v></c>` : `<c r="${ref}" t="s"><v>${text(cellString(s))}</v></c>`;
          }
        }
        xml += "</row>";
      }
      await sheet.add(xml);
    }
    await sheet.add(`</sheetData><autoFilter ref="${range}"/>`
      + `<ignoredErrors><ignoredError sqref="${range}" numberStoredAsText="1"/></ignoredErrors></worksheet>`);
    const sst = zipPart("xl/sharedStrings.xml");
    let items = `${XML_HEAD}<sst xmlns="${NS_MAIN}" count="${textCells}" uniqueCount="${strings.size}">`;
    let k = 0;
    for (const s of strings.keys()) {
      items += `<si><t${/^\s|\s$/.test(s) ? ' xml:space="preserve"' : ""}>${xmlText(s)}</t></si>`;
      if ((k += 1) % XLSX_CHUNK_ROWS === 0) { await sst.add(items); items = ""; }
    }
    await sst.add(`${items}</sst>`);
    const book = `${XML_HEAD}<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_REL}"><bookViews><workbookView/></bookViews>`
      + `<sheets><sheet name="${xmlText(name)}" sheetId="1" r:id="rId1"/></sheets><definedNames>`
      + `<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">`
      + `${xmlText(`'${name.replace(/'/g, "''")}'!$A$1:$${letters[letters.length - 1]}$${rows.length + 1}`)}</definedName>`
      + "</definedNames></workbook>";
    return zipBlob(await Promise.all([
      onePart("[Content_Types].xml", XLSX_TYPES), onePart("_rels/.rels", XLSX_RELS), onePart("xl/workbook.xml", book),
      onePart("xl/_rels/workbook.xml.rels", XLSX_BOOK_RELS), onePart("xl/styles.xml", XLSX_STYLES),
      sst.done(), sheet.done(),
    ]), XLSX_TYPE);
  }

  /** "A" for column 0, … "Z", "AA", "AB"… */
  function columnLetters(c) {
    let s = "";
    for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
    return s;
  }

  /** How many characters a value takes in its cell, for the width of its column. */
  function shownLength(v, kind) {
    if (v == null || v === "") return 0;
    if (typeof v === "boolean") return 5;
    if (typeof v !== "number" || !Number.isFinite(v)) {
      return Math.min(typeof v === "object" ? JSON.stringify(v).length : String(v).length, XLSX_MAX_TEXT);
    }
    if (kind !== "num" || !Number.isInteger(v)) return String(v).length;
    if (Math.abs(v) >= 1e21) return nf.format(v).length;     // (String() would write 1e+21)
    const digits = String(Math.abs(v)).length;                // #,##0: a comma between every 3 digits
    return digits + Math.floor((digits - 1) / 3) + (v < 0 ? 1 : 0);
  }

  const isHighSurrogate = (code) => (code & 0xFC00) === 0xD800;   // the first half of a character such as an emoji

  /** A text as a cell holds it: at most 32,767 characters, cut before (not inside) a character such as an emoji. A
      lone half of such a character (broken text) becomes U+FFFD here, as UTF-8 would make it anyway, so that two
      such texts that end up the same share one shared string. */
  function cellString(s) {
    const t = typeof s.toWellFormed === "function" ? s.toWellFormed() : s;
    return t.length <= XLSX_MAX_TEXT ? t
      : t.slice(0, isHighSurrogate(t.charCodeAt(XLSX_MAX_TEXT - 1)) ? XLSX_MAX_TEXT - 1 : XLSX_MAX_TEXT);
  }

  /** Excel's day number of a real "YYYY-MM-DD" date from 1900-03-01 on, else null (remembered in ``memo``). */
  function excelDay(s, memo) {
    let day = memo.get(s);
    if (day === undefined) {
      const ms = /^\d{4}-\d{2}-\d{2}$/.test(s) ? Date.parse(s) : NaN;
      // (the check against the text again: a date such as 2027-02-30 is not taken as 2027-03-02)
      day = Number.isFinite(ms) && new Date(ms).toISOString().slice(0, 10) === s ? (ms - EXCEL_DAY0) / DAY_MS : null;
      if (day !== null && day < 61) day = null;
      memo.set(s, day);
    }
    return day;
  }

  const XML_ESCAPES = { __proto__: null, "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" };

  /** A text for the XML of the file. & < > " are escaped for XML. A character XML cannot hold (a control
      character, U+FFFE, U+FFFF), and CR (which XML would read as a line feed), is written as Excel itself writes it:
      _x000D_. A text that looks like such an escape (_x0041_) stays as it is (its _ is written _x005F_). */
  const xmlText = (s) => s.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, "_x005F_")
    .replace(/[\u0000-\u0008\u000B-\u001F\uFFFE\uFFFF]/g, (ch) => `_x${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")}_`)
    .replace(/[&<>"]/g, (ch) => XML_ESCAPES[ch]);

  /** Give the page a turn (to draw, and to answer the user) before going on. */
  const nextTurn = () => (typeof scheduler === "object" && scheduler && typeof scheduler.yield === "function"
    ? scheduler.yield() : new Promise((resolve) => setTimeout(resolve, 0)));

  let canDeflate = typeof CompressionStream === "function";   // false once "deflate-raw" was refused (older browser)

  /** A part of the zip file, given a piece of text at a time (written as UTF-8). Its CRC-32 and size are kept as
      it grows. From XLSX_PACK_FROM bytes on, the browser deflates it (CompressionStream) as the pieces come; a smaller
      part, or any part where the browser cannot, is stored as it is. done() gives the finished part to zipBlob. */
  function zipPart(path) {
    let pieces = [];                             // the bytes so far, while the part is not being deflated
    let size = 0;
    let crc = 0;
    let writer = null;                           // the deflate stream, once the part is big enough
    let packed = null;                           // what comes out of it
    return {
      async add(content) {
        const bytes = utf8.encode(content);
        size += bytes.length;
        crc = crc32(bytes, crc);
        if (writer) {
          await writer.write(bytes);
          return;
        }
        pieces.push(bytes);
        if (size < XLSX_PACK_FROM || !canDeflate) return;
        let stream;
        try {
          stream = new CompressionStream("deflate-raw");
        } catch (e) {
          canDeflate = false;
          return;
        }
        writer = stream.writable.getWriter();
        packed = new Response(stream.readable).arrayBuffer();
        packed.catch(() => {});                  // (a failure is reported by done(), not as an unhandled rejection)
        const kept = pieces;
        pieces = null;
        for (const piece of kept) await writer.write(piece);
      },
      async done() {
        if (writer) {
          await writer.close();
          pieces = [new Uint8Array(await packed)];
        }
        return { path, crc, size, method: writer ? 8 : 0, body: pieces };
      },
    };
  }

  /** A small part of the zip file, of one text. */
  async function onePart(path, content) {
    const part = zipPart(path);
    await part.add(content);
    return part.done();
  }

  /** The zip file of ``parts`` (zipPart().done() results, in this order). */
  function zipBlob(parts, type) {
    const now = new Date();
    const time = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
    const date = (Math.max(0, now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
    const out = [];
    const central = [];
    let offset = 0;
    for (const part of parts) {
      const path = utf8.encode(part.path);
      const packedSize = part.body.reduce((n, bytes) => n + bytes.length, 0);
      const local = new DataView(new ArrayBuffer(30));
      const dir = new DataView(new ArrayBuffer(46));
      // the fields that the local header (from byte 4) and the central directory entry (from byte 6) share:
      // version needed 2.0, flags 0, method, time, date, CRC-32, packed size, size, path length
      for (const [v, at] of [[local, 4], [dir, 6]]) {
        v.setUint16(at, 20, true);
        v.setUint16(at + 4, part.method, true);
        v.setUint16(at + 6, time, true);
        v.setUint16(at + 8, date, true);
        v.setUint32(at + 10, part.crc, true);
        v.setUint32(at + 14, packedSize, true);
        v.setUint32(at + 18, part.size, true);
        v.setUint16(at + 22, path.length, true);
      }
      local.setUint32(0, 0x04034b50, true);
      dir.setUint32(0, 0x02014b50, true);
      dir.setUint16(4, 20, true);                // made by: version 2.0
      dir.setUint32(42, offset, true);           // where its local header starts
      out.push(local, path, ...part.body);
      central.push(dir, path);
      offset += 30 + path.length + packedSize;
    }
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true);
    end.setUint16(8, parts.length, true);
    end.setUint16(10, parts.length, true);
    end.setUint32(12, central.reduce((n, piece) => n + piece.byteLength, 0), true);
    end.setUint32(16, offset, true);
    return new Blob([...out, ...central, end], { type });
  }

  let crcTable = null;

  /** The CRC-32 (the zip checksum) of ``bytes``, going on from ``crc``: the CRC-32 of the bytes before them (0: none). */
  function crc32(bytes, crc = 0) {
    if (!crcTable) {
      crcTable = new Int32Array(256);
      for (let n = 0; n < 256; n += 1) {
        let c = n;
        for (let k = 0; k < 8; k += 1) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
        crcTable[n] = c;
      }
    }
    let c = crc ^ -1;
    for (let i = 0; i < bytes.length; i += 1) c = crcTable[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ -1) >>> 0;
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
        renderAccounts();
        updateStyleUi();
        return;
      }
      updateCustomerInfo();
      if (state.files.length && !state.busy) run();
    });
    els.accountOptions.addEventListener("change", () => {
      if (state.files.length && !state.busy && !confirmDiscard()) {
        // cancelled: the account of the result on screen stays chosen
        for (const input of els.accountOptions.querySelectorAll("input")) input.checked = input.value === state.account;
        return;
      }
      const customer = selectedCustomer();
      if (customer) state.accounts.set(customer, selectedAccount());
      if (state.files.length && !state.busy) run();
    });
    els.tabOptions.addEventListener("change", (e) => {
      if (state.busy || !confirmDiscard()) { updateTabUi(); return; }       // cancelled: the month on screen stays chosen
      state.tab.chosen = e.target.value;
      run();
    });
    els.styleInput.addEventListener("input", () => { state.styleTyped = styleWaiting() !== ""; updateStyleUi(); });
    els.styleInput.addEventListener("keydown", (e) => {
      if (e.key !== "Enter" || e.isComposing) return;
      e.preventDefault();
      if (!e.repeat) readWithStyle();
    });
    els.styleInput.addEventListener("blur", keepStyleShown);
    els.styleRead.addEventListener("click", readWithStyle);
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
    // The Enter that started the reading, held or pressed twice, does not cancel it: Cancel has the focus by then.
    els.cancel.addEventListener("keydown", noRepeat);
    els.cancel.addEventListener("click", (e) => {
      if (state.xhr && (e.detail > 0 || performance.now() - state.busySince > 600)) state.xhr.abort();
    });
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
