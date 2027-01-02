"""Normal viewer smoke test. No parent, utility layer or account needed."""
from pathlib import Path
import os,threading,http.server,functools
from playwright.sync_api import sync_playwright
model=Path(os.environ['MODEL']).resolve()
server=http.server.ThreadingHTTPServer(('127.0.0.1',0),functools.partial(http.server.SimpleHTTPRequestHandler,directory=str(model/'dist')))
threading.Thread(target=server.serve_forever,daemon=True).start()
with sync_playwright() as pl:
 b=pl.chromium.launch(executable_path='/usr/bin/chromium',args=['--no-sandbox','--enable-unsafe-swiftshader','--use-angle=swiftshader','--disable-dev-shm-usage'])
 p=b.new_page(viewport={'width':800,'height':620},reduced_motion='reduce',service_workers='block')
 p.set_default_timeout(150000)
 errors=[];p.on('pageerror',lambda e:errors.append(str(e)))
 p.goto('http://127.0.0.1:%s/index.html'%server.server_port,wait_until='domcontentloaded')
 p.locator('#world canvas').first.wait_for()
 p.locator('#startupLoading').wait_for(state='hidden')
 assert p.locator('header').is_visible() and p.locator('footer').is_visible()
 assert not p.locator('#utilities, a[href*="isms-staging"]').count() and p.locator('#refresh').is_visible()
 assert not p.locator('body.utilities,.assetPin,.instrumentHandle').count()
 p.locator('#details').click()
 assert p.locator('#details').get_attribute('aria-expanded')=='true'
 p.locator('#details').click()
 roof=p.locator('#roof');original=roof.get_attribute('aria-checked')
 roof.click();assert roof.get_attribute('aria-checked')!=original
 roof.click();assert roof.get_attribute('aria-checked')==original
 p.locator('#reset').click()
 assert not errors,errors
 print('PASS visitor 3D, canvas, menus, roof toggle, reset, no utility markers')
 b.close()
