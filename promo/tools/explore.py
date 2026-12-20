import asyncio, sys, json
from playwright.async_api import async_playwright
WAL = "D:/Projects/SO-input-epicom-from-excel/walmart/input/FL 3250-WN CORE DENIM SHORT - 10105330 - EPIC DESIGNERS LTD 10 27 2026 Final.xlsx"
OUT = "D:/Projects/SO-input-epicom-from-excel/promo/tools/explore"
JS = """() => {
 const out=[]; const walk=(el,d)=>{ if(d>9) return; for(const c of el.children){
   const cs=getComputedStyle(c); if(cs.display==='none'||c.hidden) continue;
   const tag=c.tagName.toLowerCase(); if(['svg','path','tr','td','li','option'].includes(tag) && d>2) {continue;}
   let t=''; if(['button','h2','h3','label','legend','th','summary','span','strong','p'].includes(tag)) t=(c.innerText||'').replace(/\\s+/g,' ').slice(0,80);
   out.push('  '.repeat(d)+tag+(c.id?'#'+c.id:'')+(c.className&&typeof c.className==='string'?'.'+c.className.trim().replace(/\\s+/g,'.'):'')+(t?' "'+t+'"':''));
   if(!['th','button','p','label'].includes(tag)) walk(c,d+1);} };
 walk(document.querySelector('#page'),0); return out.join('\\n'); }"""
async def main():
    async with async_playwright() as p:
        b = await p.chromium.launch(channel="chrome", headless=True)
        pg = await b.new_page(viewport={"width":1440,"height":810})
        await pg.goto("http://127.0.0.1:8011/")
        await pg.wait_for_timeout(800)
        open(OUT+"-0.txt","w",encoding="utf-8").write(await pg.evaluate(JS))
        await pg.screenshot(path=OUT+"-0.png")
        await pg.get_by_role("radio", name="Walmart").click() if await pg.get_by_role("radio", name="Walmart").count() else await pg.get_by_text("Walmart", exact=True).first.click()
        await pg.wait_for_timeout(500)
        await pg.set_input_files("#file-input", WAL)
        await pg.wait_for_timeout(6000)
        open(OUT+"-1.txt","w",encoding="utf-8").write(await pg.evaluate(JS))
        await pg.screenshot(path=OUT+"-1.png")
        await b.close()
asyncio.run(main())
