import sys
from pathlib import Path
from playwright.sync_api import sync_playwright
with sync_playwright() as pw:
    browser=pw.chromium.launch(executable_path='/usr/bin/chromium')
    for width in [1280,390]:
        page=browser.new_page(viewport={'width':width,'height':850},offline=True)
        page.set_default_timeout(3000)
        errors=[]
        page.on('pageerror',lambda e:errors.append(e))
        page.set_content(Path(sys.argv[1]).read_text())
        for i in range(2):
            page.locator('nav button').nth(i).click()
            page.evaluate('document.querySelector("img").decode()')
            assert page.evaluate('document.querySelector("img").naturalWidth')==1536
            assert page.locator('.pin').count()==14
            for b in page.locator('#list button').all():
                b.click()
                page.evaluate('new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(()=>resolve(true))))')
                assert page.locator('.pin[aria-pressed=true]').evaluate('b=>{const a=b.getBoundingClientRect(),v=document.getElementById("viewport").getBoundingClientRect();return a.left>=v.left && a.top>=v.top && a.right<=v.right && a.bottom<=v.bottom}')
            page.click('#toggle')
            assert page.locator('#pins').is_hidden()
            page.click('#toggle')
            page.click('#fit')
        assert not errors
        print(width,'offline passed')
        page.close()
    browser.close()
