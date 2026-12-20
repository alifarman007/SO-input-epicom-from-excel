# SO input builders

One folder per customer; each is a self-contained project (code, data, tests).

| Folder | Customer |
|---|---|
| [amazon/](amazon/) | Amazon (Order Commit file → quantity per style / colour / size / delivery date JSON) |
| [dunnes/](dunnes/) | Dunnes (Order Commit file → quantity per PO / style / colour / size JSON) |
| [walmart/](walmart/) | Walmart (AEX file → quantity per source / style / colour / size / delivery date JSON) |
| [uniqlo/](uniqlo/) | Uniqlo / GU (Raw Material Order List + Finished Goods Order List, joined on Order Plan Number → quantity per order plan / style / colour / size / delivery date JSON) |
| [quince/](quince/) | Quince (forecast file: units per style / colour, no sizes → split into sizes by the size ratio % from the buyer's mail → quantity per style / colour / size / delivery date JSON) |
| [dockers/](dockers/) | Dockers (Liverpool order file, sheet EPIC → quantity per PO / style / UPC / colour / size / delivery date JSON; IAC, RETRO, ORBICO, KARMA, BR and MODALUX are coming) |
| [portal/](portal/) | Portal: web page + API over the six extractors |

Shared virtual environment: `.venv/` at this level. Run a customer's commands from inside its folder, e.g. `cd amazon`.
