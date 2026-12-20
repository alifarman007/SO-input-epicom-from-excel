import openpyxl, json, html, datetime, os
from openpyxl.utils import get_column_letter as L
from playwright.sync_api import sync_playwright
W="D:/Projects/SO-input-epicom-from-excel/walmart/input/FL 3250-WN CORE DENIM SHORT - 10105330 - EPIC DESIGNERS LTD 10 27 2026 Final.xlsx"
Q="D:/Projects/SO-input-epicom-from-excel/quince/data/input/F1-- Forecast Epic 1202.xlsx"
OUT="D:/Projects/SO-input-epicom-from-excel/promo/shots/"
def fmt(c):
    v=c.value
    if v is None or v=='': return '',False
    if isinstance(v,bool): return str(v).upper(),False
    if isinstance(v,(datetime.datetime,datetime.date)): return v.strftime('%d %b %Y' if '/' not in c.number_format else '%m/%d/%Y'),False
    if isinstance(v,(int,float)):
        nf=c.number_format
        if '%' in nf: return f"{v*100:.{2 if '0.00' in nf else 0}f}%",True
        if isinstance(v,float) and v!=int(v):
            d=2 if ('0.00' in nf or nf=='General') else 0
            if nf=='General': return (f"{v:.2f}".rstrip('0').rstrip('.') if abs(v)<1000 else f"{v:,.2f}"),True
            return (f"{v:,.{d}f}" if ',' in nf else f"{v:.{d}f}"),True
        return (f"{int(v):,}" if (',' in nf or abs(v)>=100000) else str(int(v))),True
    return str(v),False
def build(path,sheet,r0,r1,c0,c1,fname,widths=None,cap=170,cols=None):
    wb=openpyxl.load_workbook(path,data_only=True)
    ws=wb[sheet]
    merges={}
    skip=set()
    for m in ws.merged_cells.ranges:
        if False and m.min_row>=r0 and m.min_row<=r1 and m.min_col>=c0 and m.min_col<=c1:
            merges[(m.min_row,m.min_col)]=(m.max_row-m.min_row+1,min(m.max_col,c1)-m.min_col+1)
            for r in range(m.min_row,m.max_row+1):
                for c in range(m.min_col,m.max_col+1):
                    if (r,c)!=(m.min_row,m.min_col): skip.add((r,c))
    cols=cols or list(range(c0,c1+1))
    cw=[]
    for c in cols:
        mx=0
        for r in range(r0,r1+1):
            if (r,c) in merges and merges[(r,c)][1]>1: continue
            t,_=fmt(ws.cell(r,c)); mx=max(mx,len(t))
        cw.append(max(56,min(cap,int(mx*7.4)+14)))
    if widths: cw=widths
    def fill(c):
        f=c.fill
        if f and f.fill_type=='solid':
            col=f.fgColor
            if col.type=='rgb' and col.rgb and col.rgb not in('00000000','FFFFFFFF'): return '#'+col.rgb[-6:]
        return None
    rows=[]
    for r in range(r0,r1+1):
        tds=f'<td class="rn" data-r="{r}">{r}</td>'
        for ci,c in enumerate(cols):
            if (r,c) in skip: continue
            cell=ws.cell(r,c); t,num=fmt(cell)
            st=''
            fl=fill(cell)
            if fl: st+=f'background:{fl};'
            if cell.font and cell.font.bold: st+='font-weight:600;'
            if cell.font and cell.font.color and cell.font.color.type=='rgb' and cell.font.color.rgb not in(None,'FF000000') and fl and fl.lower() in('#000000','#1f3864','#203764','#44546a','#0070c0'): st+='color:#fff;'
            span=''
            if (r,c) in merges:
                rs,cs=merges[(r,c)]; span=f' rowspan="{rs}" colspan="{cs}"'
            cls='n' if num else ''
            tds+=f'<td class="{cls}" style="{st}"{span} data-r="{r}" data-c="{c}">{html.escape(t)}</td>'
        rows.append(f'<tr>{tds}</tr>')
    hdr='<th class="corner"></th>'+''.join(f'<th style="width:{w}px;min-width:{w}px;max-width:{w}px">{L(c)}</th>' for c,w in zip(cols,cw))
    tabs=''.join(f'<div class="tab{" act" if n==sheet else ""}">{html.escape(n)}</div>' for n in wb.sheetnames)
    first=ws.cell(r0+11 if r0==5 else r0+1,c0)
    fn=os.path.basename(path)
    doc=f'''<html><head><meta charset="utf-8"><style>
*{{box-sizing:border-box}}body{{margin:0;width:1440px;height:810px;overflow:hidden;font-family:"Segoe UI";font-size:13px;background:#fff;color:#222;display:flex;flex-direction:column}}
#title{{height:34px;background:#185c37;color:#fff;display:flex;align-items:center;gap:10px;padding:0 12px;flex:none}}
.glyph{{width:20px;height:20px;background:#fff;color:#185c37;font-weight:800;border-radius:3px;text-align:center;line-height:20px;font-size:14px}}
#fb{{height:28px;border-bottom:1px solid #d4d4d4;background:#f7f7f7;display:flex;align-items:center;flex:none;font-size:12.5px}}
#fb .nb{{width:70px;border-right:1px solid #d4d4d4;padding:0 8px;height:100%;line-height:28px}}#fb .fx{{padding:0 10px;color:#777;font-style:italic;border-right:1px solid #d4d4d4;height:100%;line-height:28px}}#fb .fv{{padding:0 10px}}
#grid{{flex:1;overflow:hidden;position:relative}}
table{{border-collapse:collapse;table-layout:fixed}}td,th{{border:1px solid #e1e1e1;height:24px;padding:0 5px;white-space:nowrap;overflow:hidden;text-overflow:clip;line-height:22px}}
th{{padding:0;background:#f0f0f0;font-weight:400;color:#555;text-align:center;font-size:12px}}.rn{{background:#f0f0f0;color:#555;text-align:center;width:46px;min-width:46px;font-size:12px;padding:0}}.corner{{width:46px;min-width:46px}}
td.n{{text-align:right}}
#tabs{{height:30px;background:#f0f0f0;border-top:1px solid #d4d4d4;display:flex;align-items:flex-end;flex:none;padding-left:46px;gap:2px}}
.tab{{padding:0 14px;height:26px;line-height:26px;color:#444;font-size:12.5px;border-right:1px solid #ccc;white-space:nowrap}}.act{{background:#fff;color:#185c37;font-weight:600;border-top:2px solid #185c37;border-bottom:none}}
</style></head><body>
<div id="title"><div class="glyph">X</div><span>{html.escape(fn)} - Excel</span></div>
<div id="fb"><div class="nb">{L(c0)}{r0}</div><div class="fx">fx</div><div class="fv">{html.escape(fmt(ws.cell(r0,c0))[0][:80])}</div></div>
<div id="grid"><table style="width:{46+sum(cw)}px"><colgroup><col style="width:46px">{''.join(f'<col style="width:{w}px">' for w in cw)}</colgroup><tr>{hdr}</tr>{''.join(rows)}</table></div>
<div id="tabs">{tabs}</div></body></html>'''
    open(f"D:/Projects/SO-input-epicom-from-excel/promo/tools/{fname}.html","w",encoding="utf-8").write(doc)
    return fname
def shoot(fname,png,boxjs):
    with sync_playwright() as p:
        b=p.chromium.launch(channel="chrome",headless=True)
        pg=b.new_page(viewport={'width':1440,'height':810},device_scale_factor=2)
        pg.goto("file:///D:/Projects/SO-input-epicom-from-excel/promo/tools/"+fname+".html")
        pg.evaluate("document.fonts.ready"); pg.wait_for_timeout(400); pg.mouse.move(1430,5)
        pg.screenshot(path=OUT+png)
        boxes=pg.evaluate("""()=>{const R=e=>{const r=e.getBoundingClientRect();return [Math.round(r.x),Math.round(r.y),Math.round(r.width),Math.round(r.height)]};
        const o={grid:R(document.querySelector('#grid')),title_bar:R(document.querySelector('#title')),sheet_tabs:R(document.querySelector('#tabs'))};
        const U=(rs,cs)=>{const els=[...document.querySelectorAll('td[data-r]')].filter(e=>e.dataset.c&&rs.includes(+e.dataset.r)&&cs.includes(+e.dataset.c));if(!els.length)return null;let x0=1e9,y0=1e9,x1=0,y1=0;els.forEach(e=>{const r=e.getBoundingClientRect();x0=Math.min(x0,r.left);y0=Math.min(y0,r.top);x1=Math.max(x1,r.right);y1=Math.max(y1,r.bottom)});return [Math.round(x0),Math.round(y0),Math.round(Math.min(x1,1440)-x0),Math.round(Math.min(y1,780)-y0)]};
        const rng=(a,b)=>Array.from({length:b-a+1},(_,i)=>a+i);
        const spec=%s;for(const k in spec){o[k]=U(rng(...spec[k][0]),rng(...spec[k][1]))}
        return o}"""%boxjs)
        b.close()
    return boxes
