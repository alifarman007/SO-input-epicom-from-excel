"""Promo screenshots of the SO Portal Sales Order page (port 8011). Writes promo/shots/*.png + manifest.json."""
import asyncio, json, re, sys
from playwright.async_api import async_playwright

BASE = "http://127.0.0.1:8011/"
WAL = "D:/Projects/SO-input-epicom-from-excel/walmart/input/FL 3250-WN CORE DENIM SHORT - 10105330 - EPIC DESIGNERS LTD 10 27 2026 Final.xlsx"
QUI = "D:/Projects/SO-input-epicom-from-excel/quince/data/input/F1-- Forecast Epic 1202.xlsx"
SHOTS = "D:/Projects/SO-input-epicom-from-excel/promo/shots/"
ONLY = set(sys.argv[1:])
CSS = ".fact-num dd{overflow-wrap:normal;white-space:nowrap}"
manifest = {"viewport": [1440, 810], "scale": 2, "shots": []}
facts = {}


async def bx(loc):
    try:
        if await loc.count() == 0:
            return None
        b = await loc.first.bounding_box()
    except Exception:
        return None
    if not b or b["width"] <= 0 or b["height"] <= 0:
        return None
    if b["x"] + b["width"] <= 0 or b["y"] + b["height"] <= 0 or b["x"] >= 1440 or b["y"] >= 810:
        return None
    return [round(b["x"]), round(b["y"]), round(b["width"]), round(b["height"])]


async def settle(pg, mouse=True):
    await pg.evaluate("document.fonts.ready.then(() => true)")
    if mouse:
        await pg.mouse.move(1436, 4)
    await pg.wait_for_timeout(450)


async def shot(pg, name, title, what, boxes, mouse=True):
    await settle(pg, mouse)
    await pg.screenshot(path=SHOTS + name + ".png")
    out = {}
    for k, loc in boxes.items():
        b = await bx(loc)
        if b:
            out[k] = b
    manifest["shots"].append({"file": name + ".png", "title": title, "what": what, "boxes": out})
    print("shot", name, len(out), "boxes", flush=True)


async def scroll_to(pg, selector, offset=16):
    await pg.evaluate("([s, o]) => { const e = document.querySelector(s); const y = e.getBoundingClientRect().top + window.scrollY - o; window.scrollTo(0, Math.max(0, y)); }", [selector, offset])
    await pg.wait_for_timeout(200)


def th(pg, label):
    return pg.locator("table.grid thead th").filter(has_text=re.compile(r"^\s*" + re.escape(label) + r"\s*$"))


async def new_page(b):
    ctx = await b.new_context(viewport={"width": 1440, "height": 810}, device_scale_factor=2, bypass_csp=True)
    pg = await ctx.new_page()
    pg.on("dialog", lambda d: asyncio.ensure_future(d.accept()))
    await pg.goto(BASE)
    await pg.add_style_tag(content=CSS)
    await pg.wait_for_function("() => /OK/i.test(document.querySelector('#health-text')?.textContent || '')", timeout=15000)
    return pg


def upload_boxes(pg):
    d = {"customer_control": pg.locator("#customer-options"), "customer_label": pg.locator("#customer-set legend"),
         "customer_hint": pg.locator("#customer-hint"), "drop_zone": pg.locator("#drop"),
         "upload_card": pg.locator("#upload"), "server_ok": pg.locator("#health")}
    for n, t in [("amazon", "Amazon"), ("dunnes", "Dunnes Stores"), ("walmart", "Walmart"), ("uniqlo", "Uniqlo"), ("quince", "Quince")]:
        d["customer_" + n] = pg.locator("#customer-options label.seg-option", has_text=t)
    return d


def table_boxes(pg):
    d = {"lines_table": pg.locator(".table-wrap"), "header_row": pg.locator("table.grid thead tr"),
         "first_row": pg.locator("table.grid tbody tr").first,
         "select_all_box": pg.locator("table.grid thead input[type=checkbox]"),
         "file_no_header": pg.locator("table.grid thead th").last,
         "quantity_cell": pg.locator("table.grid tbody tr").first.locator("td.num").last,
         "search_box": pg.locator(".lines-find input.filter"), "lines_view_switch": pg.locator(".lines-find .seg"),
         "lines_caption": pg.locator(".lines-out .caption"), "download_excel": pg.locator("button.btn-excel"),
         "tab_lines": pg.locator("#tab-lines"), "tab_json": pg.locator("#tab-json")}
    for n, t in [("style", "Style"), ("colour", "Colour"), ("size", "Size"), ("in_store", "In-store date"),
                 ("delivery_date", "Delivery date"), ("quantity", "Quantity"), ("po", "PO")]:
        d[n + "_header"] = th(pg, t)
    return d


def assign_boxes(pg):
    return {"assign_card": pg.locator("section.card.assign"), "assign_title": pg.locator("#assign-title"),
            "buyer_input": pg.locator("#buyer-input"), "assign_progress": pg.locator(".assign-progress"),
            "selection_text": pg.locator(".assign-selection"),
            "calc_delivery_btn": pg.get_by_role("button", name="Calculate delivery date"),
            "file_pick": pg.locator("#file-pick"), "assign_btn": pg.locator(".assign-actions .btn-primary"),
            "remove_file_no_btn": pg.get_by_role("button", name="Remove file no"),
            "clear_selection_btn": pg.get_by_role("button", name="Clear selection")}


def result_top_boxes(pg):
    d = {"file_chip": pg.locator("#file-row"), "file_name": pg.locator("#file-name"), "run_again": pg.locator("#run-again"),
         "status_banner": pg.locator("#banner"), "status_title": pg.locator(".banner-title"), "status_msg": pg.locator(".banner-msg"),
         "facts_row": pg.locator("dl.facts"), "fact_customer": pg.locator(".fact-customer"), "fact_file": pg.locator(".fact-file"),
         "warnings": pg.locator(".problems"), "tabs": pg.locator(".tabs"), "customer_control": pg.locator("#customer-options")}
    return d


async def fact_boxes(pg, d):
    n = await pg.locator(".fact-num").count()
    for i in range(n):
        f = pg.locator(".fact-num").nth(i)
        label = (await f.locator("dt").inner_text()).strip().lower()
        d["total_" + re.sub(r"[^a-z0-9]+", "_", label).strip("_")] = f
    return d


async def walmart(b):
    pg = await new_page(b)
    await shot(pg, "01-empty", "Sales Order page, no customer chosen",
               "The SO Portal Sales Order page just opened: the Customer choice (Amazon, Dunnes Stores, Walmart, Uniqlo, Quince) and the drop zone for the order Excel file; no file yet.",
               upload_boxes(pg))
    await pg.locator("#customer-options label.seg-option", has_text="Walmart").click()
    await shot(pg, "02-walmart-selected", "Walmart chosen",
               "Walmart is selected in the Customer control; the hint names the expected file (AEX file, Store Summary + Pack Details sheets) and the drop zone waits for it.",
               upload_boxes(pg))
    await pg.set_input_files("#file-input", WAL)
    await pg.wait_for_selector("#tab-lines", timeout=60000)
    await pg.wait_for_timeout(600)
    facts["walmart_banner"] = await pg.locator("#banner").inner_text()
    facts["walmart_facts"] = await pg.locator("dl.facts").inner_text()
    await scroll_to(pg, "#upload", 16)
    await shot(pg, "03-walmart-result-top", "Walmart AEX file read",
               "Right after the upload: the file chip, the green PASS banner (order lines, units, styles, in-store dates, all checks passed) and the totals row.",
               await fact_boxes(pg, result_top_boxes(pg)))
    # 04 lines table
    await scroll_to(pg, ".lines-tools", 12)
    await shot(pg, "04-walmart-lines", "Order lines: style, colour, size, dates, quantity",
               "The order-lines table built from the AEX file: one line per PO / style / colour / size with in-store date, delivery date, quantity and file number columns.",
               table_boxes(pg))
    # 05 colour filter
    ncol = await pg.evaluate("() => { const ths=[...document.querySelectorAll('table.grid thead th')]; const i=ths.findIndex(t=>t.textContent.trim()==='Colour'); return new Set([...document.querySelectorAll('table.grid tbody tr')].map(r=>r.children[i]?.textContent)).size }")
    col = "Colour" if ncol > 1 else "Size"
    facts["filter_column"] = f"{col} (colour distinct values in rendered rows: {ncol})"
    await scroll_to(pg, ".lines-tools", 12)
    await th(pg, col).locator(".colf-btn").click()
    await pg.wait_for_selector(".colf", timeout=5000)
    await pg.wait_for_timeout(300)
    facts["filter_values"] = await pg.locator(".colf-list").inner_text()
    pop = {"filter_popup": pg.locator(".colf"), "filter_title": pg.locator(".colf-title"), "filter_search": pg.locator(".colf-search"),
           "filter_select_all": pg.locator(".colf-all"), "filter_values": pg.locator(".colf-list"),
           "filter_first_value": pg.locator(".colf-list li").first, "filter_clear": pg.locator(".colf-clear"),
           "filter_cancel": pg.locator(".colf-foot .btn").nth(1), "filter_ok": pg.locator(".colf-foot .btn-primary"),
           "filter_button": th(pg, col).locator(".colf-btn"), (col.lower() + "_header"): th(pg, col),
           "lines_table": pg.locator(".table-wrap")}
    await shot(pg, "05-walmart-filter-open", f"Excel-style filter on {col}",
               f"The {col} column filter pop-up: a search box, Select all, and every {col.lower()} value ticked with its line count, plus Clear filter / Cancel / OK.",
               pop, mouse=False)
    # 06 keep two values
    await pg.locator(".colf-all input").click()
    if await pg.locator(".colf-all input").is_checked():
        await pg.locator(".colf-all input").click()
    items = pg.locator(".colf-list li input[type=checkbox]")
    await items.nth(0).click()
    if await items.count() > 2:
        await items.nth(1).click()
    await pg.locator(".colf-foot .btn-primary").click()
    await pg.wait_for_timeout(400)
    facts["filter_chips"] = await pg.locator(".colf-chips").inner_text()
    facts["filter_caption"] = await pg.locator(".lines-out .caption").inner_text()
    await scroll_to(pg, ".lines-tools", 12)
    d = table_boxes(pg)
    d.update({"chips_row": pg.locator(".colf-chips"), "filter_chip": pg.locator(".colf-chip").first,
              "filter_chip_remove": pg.locator(".colf-chip-x").first, "clear_all_filters": pg.locator(".colf-clear-all")})
    await shot(pg, "06-walmart-filter-applied", "Filtered lines",
               f"Only two {col.lower()} values kept: the 'Filtered by' chip row above the table, the {col} heading marked as filtered and the shorter line count.",
               d)
    await pg.locator(".colf-clear-all").click()
    await pg.wait_for_timeout(300)
    # 07 select all
    await pg.locator("table.grid thead input[type=checkbox]").click()
    await pg.wait_for_timeout(300)
    facts["selection_text"] = await pg.locator(".assign-selection").inner_text()
    await scroll_to(pg, "section.card.assign", 16)
    d = assign_boxes(pg)
    d.update({"lines_table": pg.locator(".table-wrap"), "header_row": pg.locator("table.grid thead tr"),
              "select_all_box": pg.locator("table.grid thead input[type=checkbox]"), "first_row": pg.locator("table.grid tbody tr").first})
    await shot(pg, "07-walmart-select-lines", "All lines selected",
               "Every line is selected (header box ticked, rows highlighted); the File numbers card offers Calculate delivery date, the file-number picker, Assign, Remove file no and Clear selection.",
               d)
    # 08 days gap
    await pg.get_by_role("button", name="Calculate delivery date").click()
    await pg.wait_for_selector("dialog.gap-dialog[open]", timeout=5000)
    await pg.wait_for_timeout(400)
    facts["gap_dialog"] = await pg.locator("dialog.gap-dialog").inner_text()
    facts["gap_rows"] = await pg.evaluate("() => [...document.querySelectorAll('.gap-table tbody tr')].map(r => [...r.querySelectorAll('td,th')].map(c => (c.querySelector('input')?.value ?? c.textContent).trim()).join(' | '))")
    g = {"gap_dialog": pg.locator("dialog.gap-dialog"), "gap_title": pg.locator("#gap-title"), "gap_note": pg.locator(".gap-note").first,
         "gap_table": pg.locator(".gap-table"), "gap_header": pg.locator(".gap-table thead tr"), "gap_first_row": pg.locator(".gap-table tbody tr").first,
         "gap_days_input": pg.locator(".gap-table tbody tr").first.locator("input").first,
         "gap_delivery_cell": pg.locator(".gap-table tbody tr").first.locator("td").last,
         "gap_cancel": pg.locator(".gap-cancel"), "gap_ok": pg.locator(".gap-ok")}
    await shot(pg, "08-walmart-days-gap", "Delivery date = in-store date - days gap",
               "The delivery-date pop-up: one row per in-store date of the selected lines, days gap 80 by default and the delivery date it gives, with Cancel / OK.",
               g)
    await pg.locator(".gap-ok").click()
    await pg.wait_for_timeout(500)
    # assign a file number
    await pg.locator("#file-pick").click()
    await pg.wait_for_timeout(400)
    opt = pg.locator("#file-options li", has_text="EPVN-01864")
    if await opt.count():
        await opt.first.click()
    else:
        await pg.locator("#file-pick").fill("EPVN-01864")
        await pg.keyboard.press("Enter")
    await pg.wait_for_timeout(300)
    await pg.locator(".assign-actions .btn-primary").click()
    await pg.wait_for_timeout(600)
    if await pg.locator("dialog.gap-dialog[open]").count():
        await pg.locator(".gap-ok").click()
        await pg.wait_for_timeout(500)
    facts["assign_progress"] = await pg.locator(".assign-progress-text").inner_text()
    facts["rows_after"] = await pg.evaluate("() => [...document.querySelectorAll('table.grid tbody tr')].slice(0,4).map(r => r.innerText.replace(/\\s+/g,' | '))")
    facts["headers"] = await pg.evaluate("() => [...document.querySelectorAll('table.grid thead th')].map(t => t.textContent.trim())")
    if await pg.get_by_role("button", name="Clear selection").is_enabled():
        await pg.get_by_role("button", name="Clear selection").click()
    await pg.wait_for_timeout(300)
    await scroll_to(pg, ".assign-progress", 16)
    d = table_boxes(pg)
    d.update(assign_boxes(pg))
    d["file_no_cell"] = pg.locator("table.grid tbody tr").first.locator("td").last
    d["delivery_date_cell"] = pg.locator("table.grid tbody tr").first.locator("td").nth(-3)
    await shot(pg, "09-walmart-delivery-set", "Delivery dates and file numbers on every line",
               "After OK and Assign: the progress bar says every line has a file number, and each line shows its in-store date, the calculated delivery date (80 days earlier) and file number EPVN-01864.",
               d)
    # 10 JSON
    await pg.locator("#tab-json").click()
    await pg.wait_for_timeout(500)
    await scroll_to(pg, ".tabs", 12)
    await pg.evaluate("""() => { const pre = document.querySelector('.json'); if (!pre) return;
        const k = [...pre.querySelectorAll('.j-key')].find(e => /in_store_date/.test(e.textContent));
        if (k) pre.scrollTop = k.getBoundingClientRect().top - pre.getBoundingClientRect().top + pre.scrollTop - 150; }""")
    facts["json_head"] = (await pg.locator(".json").inner_text())[:600]
    j = {"tabs": pg.locator(".tabs"), "tab_json": pg.locator("#tab-json"), "json_tools": pg.locator(".json-tools"),
         "copy_json": pg.get_by_role("button", name="Copy JSON"), "download_json": pg.get_by_role("button", name="Download JSON"),
         "download_excel": pg.locator("button.btn-excel"), "json_block": pg.locator(".json")}
    for key in ["delivery_date", "in_store_date", "file_no", "quantity", "colour", "size", "style"]:
        loc = pg.locator(".json .j-key", has_text=re.compile('"?' + key + '"?'))
        n = await loc.count()
        for i in range(min(n, 40)):
            bb = await bx(loc.nth(i))
            if bb and 0 < bb[1] < 800:
                j["json_key_" + key] = loc.nth(i)
                break
    await shot(pg, "10-walmart-json", "JSON for the ERP",
               "The JSON tab: the sales-order lines as JSON with delivery_date, in_store_date and file_no on each line, and the Copy JSON / Download JSON buttons.",
               j)
    facts["json_buttons"] = await pg.locator(".json-tools").inner_text()
    await pg.context.close()


async def quince(b):
    pg = await new_page(b)
    await pg.locator("#customer-options label.seg-option", has_text="Quince").click()
    await shot(pg, "11-quince-selected", "Quince chosen",
               "A fresh page with Quince selected in the Customer control; the hint names the expected forecast file and the drop zone waits for it.",
               upload_boxes(pg))
    await pg.set_input_files("#file-input", QUI)
    await pg.wait_for_selector("section.card.ratio", timeout=60000)
    await pg.wait_for_timeout(600)
    facts["quince_banner"] = await pg.locator("#banner").inner_text()
    facts["quince_ratio_head"] = await pg.evaluate("() => [...document.querySelectorAll('.ratio-table thead th')].map(t => t.textContent.trim())")
    facts["quince_ratio_rows"] = await pg.evaluate("() => [...document.querySelectorAll('.ratio-table tbody tr')].map(r => r.innerText.replace(/\\s+/g,' '))")
    await scroll_to(pg, "section.card.ratio", 16)
    def ratio_boxes():
        d = {"ratio_card": pg.locator("section.card.ratio"), "ratio_title": pg.locator("#ratio-title"), "ratio_sub": pg.locator(".ratio-sub"),
             "ratio_table": pg.locator(".ratio-table"), "ratio_header": pg.locator(".ratio-table thead tr"),
             "ratio_all_styles_row": pg.locator(".ratio-table tbody tr").first,
             "ratio_first_style_row": pg.locator(".ratio-table tbody tr").nth(1),
             "ratio_first_input": pg.locator(".ratio-input").first, "ratio_status": pg.locator(".ratio-status"),
             "ratio_clear": pg.locator(".ratio-actions .btn-quiet"), "ratio_calculate": pg.locator(".ratio-actions .btn-primary"),
             "ratio_total_col": pg.locator(".ratio-table thead th").last, "status_banner": pg.locator("#banner")}
        return d
    await shot(pg, "12-quince-ratio-empty", "Size ratio % card",
               "The Quince forecast has no sizes, so the page asks for the buyer's size ratio: one row per style with its units, a box per size and an All styles row.",
               ratio_boxes())
    sizes = [s for s in facts["quince_ratio_head"][2:-1]]
    preset = {"XS": 10, "S": 20, "M": 25, "L": 20, "XL": 15, "XXL": 6, "XXXL": 4}
    vals = [preset.get(s.upper(), 0) for s in sizes]
    if sum(vals) != 100 or not all(vals):
        n = len(sizes)
        base = [100 // n] * n
        base[n // 2] += 100 - sum(base)
        vals = base
    facts["quince_typed"] = dict(zip(sizes, vals))
    allrow = pg.locator(".ratio-input[data-r='-1']")
    if await allrow.count() == 0:
        allrow = pg.locator(".ratio-table tbody tr").first.locator(".ratio-input")
    for i, v in enumerate(vals):
        await allrow.nth(i).click()
        await allrow.nth(i).fill(str(v))
    await pg.locator("#ratio-title").click()
    await pg.wait_for_timeout(400)
    facts["quince_ratio_status"] = await pg.locator(".ratio-status").inner_text()
    facts["quince_ratio_rows_filled"] = await pg.evaluate("() => [...document.querySelectorAll('.ratio-table tbody tr')].slice(0,3).map(r => [...r.querySelectorAll('th,td')].map(c => (c.querySelector('input')?.value ?? c.textContent).trim()).join(' | '))")
    await scroll_to(pg, "section.card.ratio", 16)
    await shot(pg, "13-quince-ratio-filled", "Ratio typed: totals 100%",
               "The size ratio typed once in the All styles row (" + ", ".join(f"{s} {v}%" for s, v in zip(sizes, vals)) + ") fills every style; each row totals 100%, ready to Calculate.",
               ratio_boxes())
    await scroll_to(pg, ".ratio-foot", 700)
    await shot(pg, "13b-quince-ratio-calculate", "Ready to Calculate",
               "Bottom of the Size ratio % card: every style at 100%, the status line ('" + facts["quince_ratio_status"] + "') and the Clear / Calculate buttons.",
               ratio_boxes())
    await pg.locator(".ratio-actions .btn-primary").click()
    await pg.wait_for_selector("#tab-lines", timeout=60000)
    await pg.wait_for_timeout(800)
    facts["quince_banner_after"] = await pg.locator("#banner").inner_text()
    facts["quince_facts"] = await pg.locator("dl.facts").inner_text() if await pg.locator("dl.facts").count() else ""
    facts["quince_headers"] = await pg.evaluate("() => [...document.querySelectorAll('table.grid thead th')].map(t => t.textContent.trim())")
    facts["quince_rows"] = await pg.evaluate("() => [...document.querySelectorAll('table.grid tbody tr')].slice(0,12).map(r => r.innerText.replace(/\\s+/g,' | '))")
    await scroll_to(pg, ".lines-tools", 12)
    await shot(pg, "14-quince-result", "Quantity per size, calculated",
               "The Quince order lines after Calculate: each colour's units split into whole units per size by the typed ratio.",
               table_boxes(pg))
    await scroll_to(pg, "#upload", 16)
    d = await fact_boxes(pg, result_top_boxes(pg))
    d["ratio_card"] = pg.locator("section.card.ratio")
    await shot(pg, "15-quince-result-top", "Quince result: status and totals",
               "Top of the Quince result after Calculate: the file chip, the status banner and the totals row.",
               d)
    await pg.context.close()


async def main():
    async with async_playwright() as p:
        b = await p.chromium.launch(channel="chrome", headless=True)
        try:
            if not ONLY or "w" in ONLY:
                await walmart(b)
            if not ONLY or "q" in ONLY:
                await quince(b)
        finally:
            await b.close()
            mp = SHOTS + "manifest.json"
            if ONLY:
                try:
                    old = json.load(open(mp, encoding="utf-8"))
                    names = {s["file"] for s in manifest["shots"]}
                    manifest["shots"] = sorted([s for s in old["shots"] if s["file"] not in names] + manifest["shots"], key=lambda s: s["file"])
                except Exception:
                    pass
            json.dump(manifest, open(mp, "w", encoding="utf-8"), indent=1)
            json.dump(facts, open("D:/Projects/SO-input-epicom-from-excel/promo/tools/facts.json", "w", encoding="utf-8"), indent=1, ensure_ascii=False)

asyncio.run(main())
