"use strict";
/* The scenes that use the real screenshots of the Sales Order page (shots/*.png, boxes from shots/manifest.json).
   Times: v = the scene's voice start; the offsets are the word times of the voice clip. */
const FULL = 4 / 3;                                              // 1440x810 view -> 1920x1080 frame
const col = (h, bottom) => [h[0], h[1], h[2], bottom - h[1]];    // a header cell stretched down to a column

/* scene 2: this is SO Portal, drop the file in as it arrives */
window.scene2 = function () {
  const sc = scene(S[1], S[2]), v = V[1], E = "01-empty.png";
  const lg = logo(sc, "left:0;width:1920px;justify-content:center;top:410px"); show(lg, v - 0.15, v + 1.85, { dy: 0, s: 0.86, d: 0.55 });
  const a = App(sc).shots([[0, E]]);
  K(a.frame, "opacity", [[v + 1.6, 0, LIN], [v + 2.1, 1]]);
  a.place([[v + 1.6, 197, 200, 1.06, 17, EASE], [v + 2.4, 197, 122, 1.06, 17], [v + 8.3, 197, 122, 1.06, 17, INOUT], [v + 9.15, 70, 224, 0.78, 22]]);
  const up = B(E, "upload_card"), dz = B(E, "drop_zone"), c = mid(dz);
  a.cam([[v + 2.2, null, 1], [v + 3.3, up, 1.2], [v + 8.25, up, 1.2], [v + 9.05, null, 1]]);
  a.hl(dz, v + 2.9, v + 8.4, { pad: 3 });
  a.cursor([[v + 2.45, 1190, 610], [v + 3.9, c[0] + 10, c[1] + 12]]);
  a.file("Customer order.xlsx", "exactly as received", [[v + 2.45, 1190, 610], [v + 3.9, c[0] - 120, c[1] - 30]], { big: 1 });
  a.file("Order commit file", ".xlsx, as received", [[v + 4.85, 430, 640], [v + 5.75, c[0] - 380, c[1] - 34]], { big: 1 });
  a.file("Source file", ".xlsx, as received", [[v + 5.9, 840, 690], [v + 6.8, c[0] - 110, c[1] - 34]], { big: 1 });
  a.file("Purchase order", ".xlsx, as received", [[v + 6.95, 1260, 640], [v + 7.9, c[0] + 160, c[1] - 34]], { big: 1 });
  cap(sc, "Drop in the customer's file, <b>exactly as it arrives</b>", v + 2.0, v + 8.45);
  [["No reformatting", 8.74], ["No templates", 9.95], ["Nothing to change", 11.05]].forEach(([t, at], i) =>
    show($(sc, "tick", "<i>" + ICON.check + "</i>" + t, "left:1262px;top:" + (410 + i * 96) + "px"), v + at, null, { dx: 34, dy: 0 }));
};

/* scene 4: Walmart, AEX file -> sales order, delivery date from the in-store date */
window.scene4 = function () {
  const sc = scene(S[3], S[4]), v = V[3];
  const E = "01-empty.png", R = "03-walmart-result-top.png", L = "04-walmart-lines.png", G = "08-walmart-days-gap.png", D = "09-walmart-delivery-set.png";
  const a = App(sc).place([[S[3], 0, 0, FULL, 0]])
    .shots([[0, E], [v + 1.72, "02-walmart-selected.png", 0.15], [v + 4.05, R, 0.45], [v + 6.35, L, 0.5], [v + 11.15, G, 0.35], [v + 13.15, D, 0.4]]);
  const up = B(E, "upload_card"), w = mid(B(E, "customer_walmart")), dz = B(E, "drop_zone"), c = mid(dz);
  const res = [280, 366, 1132, 222], tbl = B(L, "lines_table"), bot = tbl[1] + tbl[3], gd = B(G, "gap_dialog"), dt = B(D, "lines_table");
  a.cam([[S[3], null, 1], [v + 0.35, null, 1], [v + 1.2, up, 1.25], [v + 3.95, up, 1.25], [v + 4.55, res, 1.18], [v + 6.2, res, 1.18], [v + 6.9, tbl, 1.2],
    [v + 9.9, tbl, 1.2], [v + 10.7, null, 1], [v + 11.2, null, 1], [v + 11.9, gd, 1.5], [v + 13.1, gd, 1.5], [v + 13.7, dt, 1.2]]);
  a.cursor([[v + 0.7, 990, 520], [v + 1.6, w[0], w[1] + 4], [v + 2.5, w[0] + 50, w[1] + 70], [v + 3.6, c[0] - 40, c[1] + 6]]).click(v + 1.68, w[0], w[1]);
  a.file("FL 3250-WN CORE DENIM SHORT - 10105330 … Final.xlsx", "Walmart AEX file, as received", [[v + 2.5, 1300, 600], [v + 3.6, c[0] - 250, c[1] - 30]]);
  a.hl(dz, v + 2.95, v + 4.0, { pad: 3 });
  a.hl(B(R, "status_banner"), v + 4.7, v + 6.3, { pad: 3 });
  a.hl(B(R, "total_order_lines"), v + 5.25, v + 6.3, { pad: 0 }).hl(B(R, "total_units"), v + 5.5, v + 6.3, { pad: 0 });
  a.hl(col(B(L, "colour_header"), bot), v + 7.0, v + 7.92, { label: "Colour", pad: 2 })
    .hl(col(B(L, "size_header"), bot), v + 7.88, v + 8.88, { label: "Size", pad: 2 })
    .hl(col(B(L, "quantity_header"), bot), v + 8.84, v + 10.0, { label: "Quantity", pad: 2 });
  a.hl(B(G, "gap_first_row"), v + 12.0, v + 13.15, { pad: 3 });
  a.hl(col(B(D, "delivery_date_header"), dt[1] + dt[3]), v + 13.65, S[4] + 0.2, { label: "Delivery date", pad: 2 });
  cap(sc, "Take <b>Walmart</b>: choose the customer", v + 0.0, v + 2.4);
  cap(sc, "Drop in the <b>AEX file</b>", v + 2.4, v + 4.3);
  cap(sc, "In seconds, the <b>sales order is built</b>", v + 4.3, v + 6.9);
  cap(sc, "Every <b>colour</b>, every <b>size</b>, every <b>quantity</b>", v + 6.9, v + 9.9);
  cap(sc, "Ready to review", v + 9.9, v + 11.1);
  cap(sc, "<b>Delivery date</b> = in-store date minus the days gap", v + 11.1, null);
};

/* scene 5: Quince, no sizes in the forecast -> size ratio % -> quantity per size */
window.scene5 = function () {
  const sc = scene(S[4], S[5]), v = V[4];
  const Q = "src-quince.png", R0 = "12-quince-ratio-empty.png", R1 = "13-quince-ratio-filled.png", R2 = "13b-quince-ratio-calculate.png", L = "14-quince-result.png";
  const h = $(sc, "h1", "Quince's forecast, exactly as it arrives", "top:40px;left:197px;font-size:46px"); show(h, v - 0.2, v + 4.3);
  const a = App(sc).shots([[0, Q], [v + 4.55, R0, 0.5], [v + 6.3, R1, 0.45], [v + 7.3, R2, 0.4], [v + 8.35, L, 0.5]]);
  a.place([[S[4], 197, 130, 1.06, 17], [v + 4.2, 197, 130, 1.06, 17, INOUT], [v + 5.0, 0, 0, FULL, 0]]);
  const row = B(R0, "ratio_all_styles_row"), inp = mid(B(R0, "ratio_first_input")), calc = B(R2, "ratio_calculate"), cc = mid(calc), tbl = B(L, "lines_table"), bot = tbl[1] + tbl[3];
  const top = [301, 96, 844, 240];
  a.cam([[S[4], null, 1], [v + 4.6, null, 1], [v + 5.4, top, 1.45], [v + 7.2, top, 1.45], [v + 7.8, calc, 1.45], [v + 8.3, calc, 1.45], [v + 9.0, tbl, 1.18]]);
  a.hl([441, 87, 566, 672], v + 1.4, v + 4.3, { label: "Style and colour", pad: 2, big: 1 });
  a.hl([1199, 87, 192, 672], v + 2.5, v + 4.3, { label: "Units only, no sizes", pad: 2, big: 1 });
  a.cursor([[v + 4.9, 900, 430], [v + 5.6, inp[0], inp[1] + 4], [v + 7.2, inp[0] + 40, inp[1] + 50], [v + 7.95, cc[0], cc[1] + 4]]).click(v + 5.7, inp[0], inp[1]).click(v + 8.05, cc[0], cc[1]);
  a.hl(row, v + 6.55, v + 7.3, { pad: 2 });
  a.hl(col(B(L, "size_header"), bot), v + 9.5, S[5] + 0.2, { label: "Size", pad: 2 })
    .hl(col(B(L, "quantity_header"), bot), v + 9.75, S[5] + 0.2, { label: "Calculated quantity", pad: 2 });
  cap(sc, "<b>Quince</b> is different: <b>no size breakdown</b>", v + 0.0, v + 4.5);
  cap(sc, "Enter the <b>size ratio</b> as percentages", v + 4.7, v + 7.3);
  cap(sc, "The portal <b>calculates the quantity</b> for every size", v + 7.3, v + 10.5);
  cap(sc, "W-LKT-54 White: 2,157 units &rarr; <b>XS 216 · S 431 · M 539 · L 431 · XL 324 · XXL 130 · XXXL 86</b>", v + 10.5, null).style.fontSize = "31px";
};

/* scene 6: Excel-style filters on every column */
window.scene6 = function () {
  const sc = scene(S[5], S[6]), v = V[5];
  const L = "04-walmart-lines.png", F = "05-walmart-filter-open.png", A2 = "06-walmart-filter-applied.png";
  const a = App(sc).place([[S[5], 0, 0, FULL, 0]]).shots([[0, L], [v + 2.9, F, 0.22], [v + 5.0, A2, 0.4]]);
  const fb = mid(B(F, "filter_button")), ok = mid(B(F, "filter_ok")), pop = B(F, "filter_popup"), lt = B(L, "lines_table");
  a.cam([[S[5], lt, 1.12], [v + 2.75, lt, 1.12], [v + 3.5, pop, 1.42], [v + 4.9, pop, 1.42], [v + 5.7, [280, 60, 1132, 440], 1.2]]);
  a.hl(B(L, "header_row"), v + 1.3, v + 2.95, { pad: 2, label: "A filter on every column" });
  a.cursor([[v + 0.8, 1040, 470], [v + 2.6, fb[0], fb[1] + 3], [v + 4.0, fb[0] + 90, fb[1] + 200], [v + 4.75, ok[0], ok[1] + 3]]).click(v + 2.75, fb[0], fb[1]).click(v + 4.85, ok[0], ok[1]);
  a.hl(B(F, "filter_search"), v + 3.6, v + 4.3, { pad: 2 }).hl(B(F, "filter_values"), v + 4.2, v + 5.0, { pad: 2 });
  a.hl(B(A2, "filter_chip"), v + 5.6, S[6] + 0.2, { pad: 3 }).hl(B(A2, "lines_caption"), v + 5.95, S[6] + 0.2, { pad: 3 });
  cap(sc, "Need to check something?", v + 0.0, v + 1.35);
  cap(sc, "<b>Excel-style filters</b> on every column", v + 1.35, v + 3.55);
  cap(sc, "Find any <b>style, colour or date</b> in a moment", v + 3.55, null);
};

/* scene 7: file numbers, then JSON for the ERP or an Excel file */
window.scene7 = function () {
  const sc = scene(S[6], S[7]), v = V[6];
  const A1 = "07-walmart-select-lines.png", D = "09-walmart-delivery-set.png", J = "10-walmart-json.png";
  const a = App(sc).place([[S[6], 0, 0, FULL, 0]]).shots([[0, A1], [v + 1.9, D, 0.4], [v + 3.1, J, 0.45], [v + 6.05, D, 0.4]]);
  const card = B(A1, "assign_card"), pick = B(A1, "file_pick"), pk = mid(pick), ab = mid(B(A1, "assign_btn")), dt = B(D, "lines_table");
  const fcol = col(B(D, "file_no_header"), dt[1] + dt[3]), js = [280, 100, 800, 330], dx = B(D, "download_excel"), dc = mid(dx);
  a.cam([[S[6], card, 1.22], [v + 1.8, card, 1.22], [v + 2.35, fcol, 1.3], [v + 3.0, fcol, 1.3], [v + 3.7, js, 1.5], [v + 6.0, js, 1.5], [v + 6.7, dx, 1.55]]);
  a.patch(D, B(D, "file_pick"), pick, v + 1.0, v + 2.3);        // the picked number: the same box, cut from the later real screenshot
  a.cursor([[v + 0.1, 900, 330], [v + 0.8, pk[0], pk[1] + 3], [v + 1.3, pk[0], pk[1] + 3], [v + 1.65, ab[0], ab[1] + 3]]).click(v + 0.9, pk[0], pk[1]).click(v + 1.75, ab[0], ab[1]);
  a.hl(pick, v + 0.45, v + 1.9, { pad: 3, below: true, label: "File number" });
  a.hl(fcol, v + 2.3, v + 3.15, { pad: 2 });
  a.hl([330, 220, 340, 148], v + 3.9, v + 6.1, { pad: 4 });
  a.hl(B(J, "copy_json"), v + 4.95, v + 6.1, { pad: 2 }).hl(B(J, "download_json"), v + 5.15, v + 6.1, { pad: 2 });
  a.cursor([[v + 6.2, dc[0] - 260, dc[1] + 150], [v + 6.95, dc[0], dc[1] + 3]]).click(v + 7.05, dc[0], dc[1]);
  a.hl(dx, v + 6.55, S[7] + 0.2, { pad: 3 });
  cap(sc, "Give each line its <b>file number</b>", v + 0.0, v + 2.65);
  cap(sc, "Ready for the <b>ERP</b>, as <b>JSON</b>", v + 2.65, v + 6.2);
  cap(sc, "Or download it as an <b>Excel file</b>", v + 6.2, null);
};
