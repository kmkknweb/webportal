"""Run against a local checkout of each repository. All API calls use fixtures."""
from pathlib import Path
from playwright.sync_api import sync_playwright
import os, json
ROOT=Path(__file__).resolve().parents[1]
MODEL=Path(os.environ['MODEL']).resolve()
db=dict(role='admin',Equipment=[],Categories=[],Types=[],Areas=[],History=[],Attachments=[],FieldDefinitions=[],EquipmentRelations=[],DocumentLinks=[],Settings=[],Plans=[dict(id='clean-site-plan-01',name='ผังหลัก'),dict(id='b',name='B')])
for cat,title,types in [('cat0','CCTV',['กล้องภายใน']),('cat4','ประปา',['ถัง']),('cat9','ระบบบำบัดน้ำเสีย',['ถังบำบัดน้ำเสีย','ท่อระบายน้ำเสีย'])]:
 db['Categories'].append(dict(id=cat,name=title))
 db['Types']+=[dict(id=cat+'t'+str(i),category=cat,name=n) for i,n in enumerate(types)]
def seed(key,t):
 db['Equipment'].append(dict(id=key,name=key,type=t,zone='indoor',plan='clean-site-plan-01',x=.35,y=.44,status='ปกติ',rev=1))
seed('camera','cat0t0');seed('pipe','cat9t1')
legacy=dict(x=10,z=42,height=3,normal=[0,0,1],yaw=40,tilt=15,plan='clean-site-plan-01')
db['Settings'].append(dict(id='s0',name='equipment-3d:camera',value=json.dumps(legacy),rev=1))
import http.server,threading
class Static(http.server.SimpleHTTPRequestHandler):
 def translate_path(self,url):
  path=url.split('?')[0].removeprefix('/')
  root=MODEL if path.startswith('kongmakkn3d/dist/') else ROOT
  file=(root/path.partition('/')[2]).resolve()
  return str(file) if file.is_relative_to(root) and file.is_file() and '.git' not in file.parts else str(root/'__missing__')
 def log_message(self,*args):pass
server=http.server.ThreadingHTTPServer(('127.0.0.1',0),Static)
threading.Thread(target=server.serve_forever,daemon=True).start()
base='http://127.0.0.1:'+str(server.server_port)
calls=[]
def route(r):
 q=r.request
 if q.method=='POST':
  payload=q.post_data_json
  a=payload['action'];calls.append(a)
  if a=='list':v=db
  elif a=='file':v='data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
  elif a=='save':
   assert db['role']=='admin'
   table=payload['table'];rows=db[table]
   if 'id' in payload:
    row=next(x for x in rows if x['id']==payload['id'])
    assert row['rev']==payload['rev']
   else:
    row={'id':table+str(len(rows)),'rev':0};rows.append(row)
   row.update(payload['data']);row['rev']+=1;v=row['id']
  else:raise Exception(a)
  return r.fulfill(json=dict(ok=True,result=v),headers={'Access-Control-Allow-Origin':'*'})
 if not q.url.startswith(base+'/'):return r.abort()
 return r.continue_()
with sync_playwright() as pl:
 b=pl.chromium.launch(executable_path='/usr/bin/chromium',headless=True,args=['--no-sandbox','--disable-dev-shm-usage','--enable-unsafe-swiftshader','--use-angle=swiftshader'])
 p=b.new_page(service_workers='block',viewport=dict(width=1024,height=768),is_mobile=True,has_touch=True,reduced_motion='reduce')
 errors=[]
 p.on('pageerror',lambda e: (errors.append(str(e)[:160]),print('error',e.stack[:350])))
 p.route('**/*',route)
 p.set_default_timeout(65000)
 p.add_init_script("""sessionStorage.setItem('portalToken','mock')
 window.messages=[];window.addEventListener('message',e=>{if(e.data?.channel==='isms-plan-1'&&e.data.kind==='draw')window.pins=e.data.items;if(e.data?.channel==='isms-view-1')messages.push(e.data)})""")
 def click(name):p.get_by_role('button',name=name,exact=True).first.click()
 def label(name):return p.get_by_label(name,exact=True)
 def choose(name,v):label(name).select_option(v)
 def wait():p.locator('#loadingPopup').wait_for(state='hidden')
 def box():return [round(n) for n in p.locator('.assetStage').bounding_box().values()]
 def img(name):
  if os.getenv('PROOFS'):p.screenshot(path=os.environ['PROOFS']+'/'+name+'.jpg',quality=80,timeout=45000)
 def ready():
  p.locator('iframe').wait_for()
  p.locator('.assetProgress').wait_for(state='hidden',timeout=150000)
  return p.frames[1]
 def register(cat,t,n):
  choose('ระบบ',cat);choose('ประเภทอุปกรณ์',t);choose('พื้นที่','indoor');choose('สถานะอุปกรณ์','ปกติ')
  click('＋ เพิ่มอุปกรณ์')
  p.locator('form [name=name]').fill(n);p.locator('form [name=status]').select_option('ปกติ')
  im=p.locator('.newPosition img');im.click(position={'x':int(im.bounding_box()['width']*.33),'y':int(im.bounding_box()['height']*.47)})
  click('บันทึก');wait()
  assert sum(a['name']==n for a in db['Equipment'])==1
  assert label('เลือกอุปกรณ์').input_value()==db['Equipment'][-1]['id']
 def persist():
  click('บันทึก 3D');wait();assert 'บันทึกตำแหน่ง' in p.locator('#msg').inner_text()
  return json.loads(db['Settings'][-1]['value'])
 try:
  p.goto(base+'/webportal/isms-staging.html',wait_until='domcontentloaded')
  p.locator('#map').wait_for();assert not p.locator('iframe').count()
  assert label('ระบบ').input_value()=='';print('Default 2D OK')
  register('cat4','cat4t0','Tank')
  orig=dict(db['Equipment'][-1])
  label('ค้นหาอุปกรณ์').fill('Tank')
  values=lambda:[label(k).input_value() for k in ['ผังอาคาร','ระบบ','พื้นที่','ประเภทอุปกรณ์','สถานะอุปกรณ์','ค้นหาอุปกรณ์','เลือกอุปกรณ์']]
  values2=values();land=box();img('two')
  p.set_viewport_size(dict(width=768,height=1024));portrait=box()
  if not os.getenv('TEST_3D'):
   before=json.dumps([db["Equipment"],db["Settings"]])
   paused=p.locator('button[data-view="6"]')
   def check_pause():
    assert paused.is_disabled() and paused.locator('small').inner_text()=='พักการพัฒนาชั่วคราว'
    assert paused.evaluate("b=>getComputedStyle(b.querySelector('small')).color===getComputedStyle(b).color")
    paused.evaluate('b=>b.click()')
    assert not p.locator('iframe').count() and p.locator('#map').is_visible()
    assert p.locator('button[data-view="1"]').get_attribute('aria-current')=='page'
   for w,h in [(768,1024),(1024,768),(1366,768),(600,850),(390,844),(320,640)]:
    p.set_viewport_size(dict(width=w,height=h))
    check_pause()
    assert paused.evaluate('b=>b.getBoundingClientRect().right<=innerWidth && b.scrollWidth<=b.clientWidth+1 && b.scrollHeight<=b.clientHeight+1'),w
    img('pause'+str(w))
   p.set_viewport_size(dict(width=1024,height=768))
   assert values()==values2
   click('รายละเอียด')
   assert p.locator('dialog[open]').count() and not p.get_by_text('ดูบนผัง 3D').count()
   p.locator('dialog[open]').first.evaluate('d=>d.close()')
   click('ทะเบียนอุปกรณ์');click('ผัง 2D')
   p.locator('#map').wait_for();check_pause()
   for role in ('admin','viewer'):
    db['role']=role
    p.goto(base+'/webportal/isms-staging.html?view=3d',wait_until='domcontentloaded')
    p.locator('#map').wait_for();wait();check_pause()
    assert 'view=3d' not in p.url
   assert not errors and json.dumps([db['Equipment'],db['Settings']])==before,errors
   print('PASS paused 3D, detail, 2D registry, layouts and legacy links for both roles')
   raise SystemExit(0)
  click('ผัง 3D');fr=ready()
  assert not p.get_by_role('button',name='＋ เพิ่มอุปกรณ์').count()
  assert values()==values2 and portrait==box(),(values2,values(),portrait,box())
  assert fr.evaluate("pins.length===1&&pins[0].shape==='tank'")
  print('Automatic registration, filters + portrait OK',portrait)
  p.set_viewport_size(dict(width=1024,height=768));assert land==box(),(land,box())
  print('landscape OK',land)
  print('ground',p.locator('.measure').inner_text());img('three')
  click('ย้ายตำแหน่ง')
  stage=p.locator('iframe').bounding_box()
  p.mouse.click(stage['x']+stage['width']*.435,stage['y']+stage['height']*.61)
  p.wait_for_function("messages.some(m=>m.kind==='mount'||m.kind==='miss')",timeout=45000)
  print('tap',p.evaluate("messages.slice(-2)"))
  assert not p.get_by_role('button',name='ยกเลิกการย้าย').count()
  p.locator('.placement summary').last.click()
  click('+10%')
  pos=persist()
  assert pos['mode']=='floor' and abs(pos['height']-pos['sizeY']/2-pos['ground'])<.0001
  assert db['Equipment'][-1]==orig
  print('floor and scale OK')
  choose('การติดตั้ง','free');click('X (ม.) +');click('Z (ม.) −');click('Y สูง (ม.) +')
  free=persist()
  for a in ['x','z','height']:assert abs(abs(pos[a]-free[a])-.05)<.001
  assert len(db['Settings'])==2
  click('ผัง 2D');p.locator('#map').wait_for();assert values()==values2
  print('Free XYZ and switch OK')
  before=db['Settings'][-1]['value']
  click('ย้ายหมุด 2D')
  plane=p.locator('#plane').bounding_box()
  p.mouse.click(plane['x']+.43*plane['width'],plane['y']+.47*plane['height'])
  click('ยืนยันตำแหน่ง');wait()
  assert db['Settings'][-1]['value']==before and abs(db['Equipment'][-1]['x']-.43)<.005
  assert label('เลือกอุปกรณ์').input_value()==orig['id']
  print('Independent 2D move OK')
  p.set_viewport_size(dict(width=390,height=844))
  assert p.evaluate("document.querySelector('.assetStage').getBoundingClientRect().height>140 && document.body.scrollWidth<=innerWidth")
  p.set_viewport_size(dict(width=1024,height=768))
  register('cat9','cat9t0','Septic');click('ผัง 3D');fr=ready()
  click('ความลึก (ม.) +');click('คืนค่า')
  assert abs(float(label('ความลึก (ม.)').input_value())-.35)<.001
  click('ความลึก (ม.) +');pos=persist()
  assert pos['mode']=='underground' and pos['depth']>.35 and pos['height']<pos['ground']
  choose('ประเภทอุปกรณ์','');click('แสดงอุปกรณ์ใต้ดิน')
  fr.wait_for_function("pins.length===2&&document.querySelectorAll('.assetPin').length===2")
  assert all('ม.' in s for s in fr.locator('.assetPin').all_text_contents())
  img('below')
  click('แสดงอุปกรณ์ใต้ดิน')
  fr.wait_for_function("!document.querySelector('.assetPin').textContent.includes('ม.')")
  print('Septic and pipe OK')
  choose('ระบบ','cat0');choose('เลือกอุปกรณ์','camera');click('ปรับมุม')
  click('หมุน (°) +');click('ก้ม (°) +');click('บันทึก 3D');wait()
  assert json.loads(db['Settings'][0]['value'])==dict(json.loads(db['Settings'][0]['value']),yaw=45,tilt=20,x=10,z=42)
  print('CCTV legacy and adjustment OK')
  p.reload(wait_until='domcontentloaded');p.locator('#map').wait_for()
  choose('ระบบ','cat9');choose('เลือกอุปกรณ์',db['Equipment'][-1]['id'])
  assert 'ยืนยันตำแหน่งติดตั้ง' in p.locator('.mountStatus').inner_text()
  db['role']='viewer';p.reload(wait_until='domcontentloaded');p.locator('#map').wait_for()
  choose('ระบบ','cat9');choose('เลือกอุปกรณ์',db['Equipment'][-1]['id']);click('ผัง 3D');fr=ready()
  assert not p.locator('.modeField').count() and not p.get_by_role('button',name='บันทึก 3D').count()
  assert fr.evaluate("pins.some(p=>p.depth>.35&&p.confirmed)")
  click('แสดงอุปกรณ์ใต้ดิน');assert not errors,errors
  assert len(db['Equipment'])==4
  print('Viewer and reload OK',calls)
 finally:
  if p.locator('#msg').count():print('message',p.locator('#msg').inner_text()[:170])
  b.close()
