from playwright.sync_api import sync_playwright
from pathlib import Path
import subprocess,json,base64
server=subprocess.Popen(['node','-e',"""const call=require('./tests/server.cjs')
require('readline').createInterface({input:process.stdin}).on('line',s=>console.log(JSON.stringify(call(JSON.parse(s)))))"""],stdin=subprocess.PIPE,stdout=subprocess.PIPE,text=True)
png=base64.b64decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=')
def route(r):
    path=r.request.url.split('/')[-1]
    if path=='api':
        print(r.request.post_data,file=server.stdin,flush=True)
        r.fulfill(body=server.stdout.readline(),content_type='application/json')
    elif path in ['isms.html','isms.js']:
        r.fulfill(body=Path(path).read_text().replace("const endpoint=''","const endpoint='/api'"),content_type='text/html; charset=utf-8' if path.endswith('html') else 'application/javascript; charset=utf-8')
    else:r.abort()
with sync_playwright() as pw:
    b=pw.chromium.launch(executable_path='/usr/bin/chromium',args=['--no-sandbox'])
    for width in [1280,390]:
        p=b.new_page(viewport={'width':width,'height':830},has_touch=True)
        p.set_default_timeout(3500)
        p.route('**/*',route)
        p.add_init_script("sessionStorage.setItem('portalToken','a')")
        p.goto('https://test.invalid/isms.html')
        def click(s):p.get_by_text(s,exact=True).first.click()
        def fill(k,v):p.locator('[name='+k+']').fill(v)
        def ready():p.wait_for_selector('body:not(.busy)');assert p.locator('#msg').inner_text()=='พร้อมใช้งาน',p.locator('#msg').inner_text()
        n='Device'+str(width)
        click('รายการ');click('+ อุปกรณ์');fill('name',n)
        p.select_option('[name=type]','cat1t0');click('บันทึก');ready()
        p.reload();click('รายการ');p.fill('main input',n)
        def item():p.locator('article button').filter(has_text=n).first.click()
        item();click('เปลี่ยนสถานะ');p.select_option('[name=status]','ชำรุด');click('บันทึก');ready()
        assert 'ชำรุด' in p.locator('article').first.inner_text()
        click('ตั้งค่า');click('ผัง · '+('0' if width==1280 else '1'));click('+ ผัง');fill('name',n+'plan')
        p.set_input_files('input[type=file]',{'name':'a.png','mimeType':'image/png','buffer':png})
        click('บันทึก');ready();click('รายการ');item();click('ปัก / ย้าย');ready()
        p.locator('#map').tap(position={'x':90,'y':90});click('ยืนยันตำแหน่ง');ready()
        p.reload();click('ผัง');ready();p.wait_for_selector('.pin')
        assert p.locator('.pin').count()==(1 if width==1280 else 2)
        click('รายการ');item();click('แก้ไข');fill('location','Zone A');click('บันทึก');ready()
        item();click('+ แนบไฟล์');fill('name','attachment')
        p.set_input_files('input[type=file]',{'name':'a.png','mimeType':'image/png','buffer':png})
        click('บันทึก');ready();item();click('attachment');ready()
        assert p.locator('dialog a').first.get_attribute('href').startswith('blob:')
        click('ปิด ×');item();click('+ เชื่อมแบบ');fill('name','drawing')
        p.select_option('[name=viewer]','water.html');click('บันทึก');ready()
        item();assert p.locator('dialog a').first.get_attribute('href')=='water.html'
        click('ปิด ×');item();click('ปัก / ย้าย');ready();click('ยกเลิก');ready()
        if width==390:
            item();click('+ เชื่อมอุปกรณ์');p.select_option('[name=kind]','power')
            p.locator('dialog select[multiple]').select_option(index=1)
            click('บันทึก');ready();item();click('ดู Device1280')
            assert 'ดู Device390' in p.locator('dialog').inner_text()
        print(width,'passed')
        p.close()
    b.close()
server.terminate()
