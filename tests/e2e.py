"""End-to-end check. From the repo folder:
  pip install playwright python-docx openpyxl reportlab pillow && playwright install chromium
  mkdir -p tests/work/fx tests/work/out && cd tests/work && python ../make_samples.py
  python -m http.server 8123 -d ../..   (in another terminal)
  python ../e2e.py
"""
import asyncio,sys,os,base64,re
from playwright.async_api import async_playwright
SHOT='--shots' in sys.argv
async def main():
  async with async_playwright() as pw:
    b=await pw.chromium.launch(); res=[]
    async def page(w=412,h=860,touch=True):
      c=await b.new_context(viewport={'width':w,'height':h},has_touch=touch,is_mobile=touch,device_scale_factor=1.5,accept_downloads=True)
      p=await c.new_page();p.set_default_timeout(6000);p.on('pageerror',lambda e:print('PAGEERR',e));p.on('console',lambda m:print('CON',m.text[:300]) if m.type in('error','warning') and 'ERR_FAILED' not in m.text else None)
      await p.goto('http://127.0.0.1:8123/');return p
    async def op(p,f):
      await p.set_input_files('#file',f)
      await p.wait_for_function("n=>App.cur&&App.cur.ed&&App.cur.rec.name===n",arg=os.path.basename(f),timeout=20000);await p.wait_for_timeout(400)
    async def save(p,f):
      s=await p.evaluate("async()=>{const b=await App.cur.ed.bytes();let s='';for(let i=0;i<b.length;i+=8192)s+=String.fromCharCode(...b.subarray(i,i+8192));return btoa(s)}")
      open(f,'wb').write(base64.b64decode(s))
    async def shot(p,n):
      if SHOT: await p.screenshot(path=f'out/{n}.png')
    p=await page(); await shot(p,'home')
    # WORD
    await op(p,'fx/a.docx');await shot(p,'word');await save(p,'out/noop.docx')
    await p.evaluate("()=>{const q=[...document.querySelectorAll('.page p')].find(x=>x.textContent.startsWith('Sales'));getSelection().collapse(q.lastChild.firstChild,8);document.querySelector('.page').focus()}")
    await p.keyboard.type(' EDIT');await p.keyboard.press('Enter');await p.keyboard.type('New para');await p.click('text="B"');await p.keyboard.type(' boldnew');await p.click('text="Bullets"')
    await p.evaluate("()=>{const c=document.querySelector('.page td p');getSelection().selectAllChildren(c);getSelection().collapseToEnd()}");await p.keyboard.type('CELL');await p.click('text="Add row"')
    n=await p.evaluate("App.cur.ed.replace('Untouched','Replaced',true)");print('replaced',n)
    await p.wait_for_timeout(600);await shot(p,'word2');await save(p,'out/a.docx')
    print('marks',await p.evaluate("[...document.querySelectorAll('.page p[data-m]')].map(x=>x.dataset.m+x.textContent)"))
    u=await p.evaluate("()=>{const a=document.querySelector('.page').innerHTML;App.cur.ed.undo();const b=document.querySelector('.page').innerHTML;App.cur.ed.redo();return [a!==b,a===document.querySelector('.page').innerHTML]}");print('undo/redo',u)
    await p.click('#back');await p.wait_for_selector('#recent li');await p.click('#recent .o');await p.wait_for_function("App.cur&&App.cur.ed");print('reopened has edit','EDIT' in await p.inner_text('.page'));await p.click('#back')
    await p.click('[data-new=docx]');await p.wait_for_function("App.cur&&App.cur.ed&&App.cur.rec.name==='Untitled.docx'");await p.click('.page');await p.select_option('#t-paragraph-style','heading 1');await p.keyboard.type('My title');await p.keyboard.press('Enter');await p.keyboard.type('Body');await p.click('text="Numbers"');await p.keyboard.press('Enter');await p.keyboard.type('Two');await p.click('text="Centre"');await p.wait_for_timeout(600);await shot(p,'wordnew');await save(p,'out/new.docx');await p.click('#back')
    # EXCEL
    for f in('a','b'):
      await op(p,f'fx/{f}.xlsx')
      if f=='a':await shot(p,'xl')
      async def cell(k,v):
        await p.tap(f'.grid td[data-k={k}]');await p.click('#cellin');await p.fill('#cellin',v);await p.keyboard.press('Enter')
      await cell('B2','100');await cell('A9','=AVERAGE(B2:B7)');await cell('B9','2027-01-01');await cell('C9','007 agent')
      print(f,'D2',await p.inner_text('td[data-k=D2]'),'D8',await p.inner_text('td[data-k=D8]'),'A9',await p.inner_text('td[data-k=A9]'),'B9',await p.inner_text('td[data-k=B9]'),'E2',await p.inner_text('td[data-k=E2]'))
      await p.tap('td[data-k=A9]');await p.click('#tools >> text="B"');await p.select_option('#t-number-format','"₹"#,##0.00');print(await p.inner_text('td[data-k=A9]'))
      await p.click('.sbar >> text="Sum up"');print('sheet2',await p.inner_text('td[data-k=A1]'),await p.inner_text('td[data-k=A2]'));await p.click('.sbar >> text="Add sheet"');await p.wait_for_timeout(200);await cell('B3','hello');await save(p,f'out/{f}.xlsx')
      for _ in range(7):await p.evaluate("App.cur.ed.undo()")
      await p.click('.sbar >> text="Sales"');print('undone D8',await p.inner_text('td[data-k=D8]'),repr(await p.inner_text('td[data-k=A9]')));await p.click('#back')
    await op(p,'fx/a.csv');await save(p,'out/noop.csv');print('csv same',open('fx/a.csv','rb').read()==open('out/noop.csv','rb').read(),open('out/noop.csv').read());await cell('B3','x;y,z');await save(p,'out/a.csv');print(open('out/a.csv').read());await shot(p,'csv');await p.click('#back')
    await op(p,'fx/a.yml');await shot(p,'yml');await save(p,'out/a.yml');print('yml same',open('fx/a.yml').read()==open('out/a.yml').read());await p.click('#back')
    await p.click('[data-new=md]');await p.wait_for_function("App.cur&&App.cur.ed&&App.cur.rec.name==='Untitled.md'");await p.click('.CodeMirror');await p.keyboard.type('# Hi\n\n<img src=x onerror=alert(1)> **b**');await p.click('text="Preview"');await p.wait_for_selector('.pre h1');print('md',await p.inner_html('.pre'));await p.click('#back')
    # PDF
    await op(p,'fx/a.pdf');await p.wait_for_timeout(1200);await shot(p,'pdf')
    async def drag(n,x1,y1,x2,y2):
      bb=await p.locator('.pv svg').nth(n).bounding_box();await p.mouse.move(bb['x']+x1*bb['width'],bb['y']+y1*bb['height']);await p.mouse.down();await p.mouse.move(bb['x']+x2*bb['width'],bb['y']+y2*bb['height'],steps=6);await p.mouse.up()
    await p.click('#tools >> text="Draw"');await drag(0,.2,.5,.6,.55);await p.click('#tools >> text="Highlight"');await drag(0,.1,.07,.3,.1)
    async def text(n,x,y,t):
      await p.click('#tools >> text="Text"');l=p.locator('.pv svg').nth(n);await l.scroll_into_view_if_needed();await p.wait_for_timeout(700);bb=await l.bounding_box();await l.click(position={'x':x*bb['width'],'y':y*bb['height']});await p.fill('#ps',t);await p.click('dialog .p')
    await text(0,.3,.3,'Hello PDF\nline two');await text(0,.3,.4,'नमस्ते');await text(1,.3,.3,'On rotated')
    await p.click('#tools >> text="Fill form"');await p.fill('#ff0','Abhishek');await p.check('#ff1');await p.click('dialog .p');await p.wait_for_timeout(800)
    await p.evaluate("document.querySelector('#stage').scrollTop=0");await p.wait_for_timeout(600);await shot(p,'pdf2')
    await p.click('[aria-label="Down, page 1"]');await p.click('[aria-label="Delete, page 3"]');await p.click('#tools >> text="Blank page"');await p.wait_for_timeout(500);await p.click('[aria-label="Rotate, page 2"]');await p.wait_for_timeout(500);await save(p,'out/a.pdf')
    await p.click('#back');await p.click('#recent .o >> nth=0');await p.wait_for_function("App.cur&&App.cur.ed");await p.wait_for_timeout(600);print('pdf restored marks',await p.locator('.an').count(),'pages',await p.locator('.pp').count());await p.click('#back')
    open('fx/x.ppt','wb').write(b'PK\x03\x04\0\0');await p.set_input_files('#file','fx/x.ppt');await p.wait_for_timeout(300);print(await p.inner_text('#toast'))
    q=await page(1280,800,False);await shot(q,'dhome');await op(q,'fx/a.docx');await shot(q,'dword');await q.click('#back');await op(q,'fx/a.xlsx');await q.mouse.move(100,200);await shot(q,'dxl')
    await q.click('td[data-k=B2]');await q.keyboard.down('Shift');await q.click('td[data-k=C7]');await q.keyboard.up('Shift');print(await q.inner_text('.sbar output'));await q.click('td[data-k=A12]');await q.keyboard.type('=1+2');await q.keyboard.press('Enter');print('typed',await q.inner_text('td[data-k=A12]'))
    for v in(p,q):print('overflow',await v.evaluate("document.documentElement.scrollWidth-innerWidth"))
    await b.close()
asyncio.run(main())
