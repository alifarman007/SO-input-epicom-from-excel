import json
from shots import *
build(W,"Store Summary",12,39,7,28,"w",widths=[130,110,130,85,92,92,92,70,82,82,82,82,82,82],cols=[7,8,9,17,19,20,21,22,23,24,25,26,27,28])
bw=shoot("w","src-walmart.png",'{header_row:[[12,12],[7,28]],colour_column:[[14,39],[9,9]],units_and_months:[[12,39],[17,21]],cluster_qty_block:[[12,39],[22,28]],style_stock_columns:[[12,39],[7,8]]}')
build(Q,"Detail",7,34,1,12,"q",widths=[160,66,74,94,80,290,196,52,44,96,96,96])
bq=shoot("q","src-quince.png",'{header_row:[[7,7],[1,12]],style_colour_columns:[[7,34],[5,7]],month_columns:[[7,34],[11,12]],attribute_column:[[7,34],[10,10]]}')
m={"shots":[{"file":"src-walmart.png","sheet":"Store Summary","what":"Walmart AEX Store Summary: one block per item (stock number, colour, brand, costs) with total units, monthly receipt plan (Mar/Apr/May) and per-cluster initial set quantities.","boxes":bw},
{"file":"src-quince.png","sheet":"Detail","what":"Quince forecast Detail sheet: style, product name and colour per row, with Open POs / Req Receipts attribute rows and monthly unit columns (Apr 27, May 27). No sizes in the file.","boxes":bq}]}
json.dump(m,open(OUT+"src-manifest.json","w"),indent=1)
print(json.dumps(m)[:1500])
