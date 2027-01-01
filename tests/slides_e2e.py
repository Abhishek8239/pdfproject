"""PowerPoint check. Run make_slides.py first, then this, from tests/work (see e2e.py)."""
from playwright.sync_api import sync_playwright
import base64
with sync_playwright() as pw:
  b=pw.chromium.launch();c=b.new_context(viewport={'width':412,'height':860},device_scale_factor=1.5,has_touch=True,is_mobile=True,service_workers='block');p=c.new_page();p.set_default_timeout(6000)
  p.on('pageerror',lambda e:print('ERR',e));p.on('console',lambda m:print('CON',m.text[:300]) if m.type in('error','warning') and 'FAILED' not in m.text else None)
  def save(f):
    s=p.evaluate("async()=>{const b=await App.cur.ed.bytes();let s='';for(let i=0;i<b.length;i+=8192)s+=String.fromCharCode(...b.subarray(i,i+8192));return btoa(s)}");open(f,'wb').write(base64.b64decode(s))
  def op(f):
    p.set_input_files('#file','fx/'+f);p.wait_for_function("n=>App.cur&&App.cur.ed&&App.cur.rec.name===n",arg=f);p.wait_for_timeout(500)
  tool=lambda t:p.click(f'#tools >> text="{t}"')
  p.goto('http://127.0.0.1:8123/');p.wait_for_timeout(300);p.screenshot(path='out/home.png')
  op('a.pptx');save('out/noop.pptx')
  n=p.locator('.pp').count()
  for i in range(n):p.locator('.sf').nth(i).scroll_into_view_if_needed();p.wait_for_timeout(200);p.locator('.sf').nth(i).screenshot(path=f'out/s{i}.png')
  # edit text: tap twice
  sh=p.locator('.sf').nth(1).locator('[data-top]').nth(1);sh.scroll_into_view_if_needed()
  sh.tap(position={'x':60,'y':12});sh.tap(position={'x':60,'y':12});print('editing',p.locator('.tb[contenteditable=true]').count())
  p.keyboard.press('End');p.keyboard.type(' EDIT');p.keyboard.press('Enter');p.keyboard.type('New line');p.keyboard.press('Shift+Home');tool('B');p.wait_for_timeout(700)
  p.screenshot(path='out/edit.png')
  p.locator('.sf').nth(0).scroll_into_view_if_needed();t=p.locator('.sf').nth(0).locator('[data-top]').nth(0);t.tap();p.select_option('#t-text-size','54');tool('Centre')
  # drag with mouse
  def drag(l,dx,dy):
    bb=l.bounding_box();x=bb['x']+bb['width']/2;y=bb['y']+bb['height']/2;p.mouse.move(x,y);p.mouse.down();p.mouse.move(x+dx,y+dy,steps=5);p.mouse.up()
  s3=p.locator('.sf').nth(2);s3.scroll_into_view_if_needed();p.wait_for_timeout(300);drag(s3.locator('[data-top]').nth(4),0,20);drag(s3.locator('.hd'),30,20)
  tool('Fill') if False else p.evaluate("()=>{const i=document.querySelector('#t-fill');i.value='#00aa55';i.onchange()}")
  # table cell
  tab=s3.locator('[data-top]').nth(1);cell=tab.locator('td').nth(4);cell.tap();cell.tap();p.keyboard.press('End');p.keyboard.type('X');p.wait_for_timeout(700)
  tool('Text box');p.keyboard.type('Added box');p.wait_for_timeout(700);p.screenshot(path='out/box.png')
  p.evaluate("document.querySelector('#stage').scrollTop=0");p.wait_for_timeout(200)
  p.click('[aria-label="Copy, slide 3"]');p.wait_for_timeout(300);p.click('[aria-label="Up, slide 2"]');p.wait_for_timeout(200)
  print('slides',p.locator('.pp').count());save('out/a.pptx')
  p.click('[aria-label="Delete, slide 2"]');p.wait_for_timeout(200);tool('Add slide');p.select_option('#sly',label='Two Content');p.click('dialog .p');p.wait_for_timeout(400);print('n',p.evaluate("App.cur.ed.replace('Key points','Main points',true)"),p.evaluate("App.cur.ed.find('rounded')"));save('out/b.pptx')
  for _ in range(20):p.evaluate("App.cur.ed.undo()")
  p.wait_for_timeout(300);save('out/undone.pptx')
  tool('Present');p.wait_for_timeout(300);p.screenshot(path='out/show.png');p.click('.slideshow >> text="End show"')
  p.click('#back');p.wait_for_selector('#home:visible');p.click('[data-new=pptx]');p.wait_for_function("App.cur&&App.cur.ed&&App.cur.rec.name=='Untitled.pptx'");p.wait_for_timeout(300);p.screenshot(path='out/new.png')
  t=p.locator('.sf [data-top]').nth(0);t.tap();t.tap();p.keyboard.type('My deck');p.wait_for_timeout(700);tool('Add slide');p.select_option('#sly','1');p.click('dialog .p');p.wait_for_timeout(300);t=p.locator('.sf').nth(1).locator('[data-top]').nth(1);t.tap();t.tap();p.keyboard.type('One');p.keyboard.press('Enter');p.keyboard.type('Two');p.wait_for_timeout(700);p.screenshot(path='out/new2.png');save('out/new.pptx');b.close()
