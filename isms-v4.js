// Shared ISMS workbench. The registry is authoritative. Only geometry and
// temporary numeric keys cross the same-origin iframe boundary.
const dimensions={
 camera:[.33,.625,.31],recorder:[.42,.32,.09],tank:[1.1,1.1,1.25],septic:[1.8,1.4,1.55],
 grease:[1,.7,.65],manhole:[.8,.8,1],pump:[.85,.55,.68],sewagePump:[.58,.45,.76],
 aerator:[1.1,.95,.6],panel:[.65,.28,.85],breaker:[.1,.08,.15],meter:[.24,.14,.24],
 pole:[.6,.24,3.1],lamp:[.35,.18,.35],pipe:[2,.09,.09],drain:[2,.22,.22],valve:[.45,.25,.32],
 filter:[.48,.21,.58],fire:[.29,.29,.77],fan:[.55,.19,.55],ac:[1,.3,.35],speaker:[.36,.25,.49],
 sensor:[.15,.08,.15],other:[.45,.35,.5]
}
const mounts={floor:'ตั้งพื้น',surface:'ยึดพื้นผิว',free:'อิสระ 3D',underground:'ใต้ดิน'}
function defaultMode(shape){
 if(['septic','grease','manhole','drain'].includes(shape))return 'underground'
 if(['tank','pump','sewagePump','aerator','pole','fire'].includes(shape))return 'floor'
 return ['pipe','valve','other','recorder'].includes(shape)?'free':'surface'
}
function autoSymbol(t){
 const rules=[
 ['septic',/บำบัด|ถังเกรอะ|septic/i],['grease',/ดักไขมัน/],['manhole',/บ่อพัก/],
 ['aerator',/เติมอากาศ/],['drain',/ท่อ.*(เสีย|ระบาย)/],['pipe',/ท่อน้ำ/],['sewagePump',/ปั๊ม.*เสีย/],
 ['camera',/กล้อง/],['recorder',/บันทึก|NVR|DVR/i],['breaker',/เบรกเกอร์|breaker/i],['meter',/มิเตอร์|meter/i],
 ['pole',/เสาไฟ|เสาสปอร์ต/],['lamp',/ไฟ|หลอด|โคม/],['fire',/ดับเพลิง/],['tank',/ถัง|tank/i],
 ['pump',/ปั๊ม/],['valve',/วาล์ว/],['filter',/กรอง/],['fan',/พัดลม/],['ac',/ปรับอากาศ|แอร์/],
 ['speaker',/ลำโพง/],['sensor',/เซนเซอร์|detector|sensor/i]]
 if(/ตู้|^M?DB$/i.test(t.name))return 'panel'
 return rules.find(([,test])=>test.test(t.name))?.[0]||'other'
}
function matches(r){
 const f=filter
 return !!f.category&&(f.category===':all'||get('Types',r.type).category===f.category)&&
  (!f.zone||f.zone===r.zone)&&(!f.type||f.type===r.type)&&(!f.status||f.status===r.status)&&
  (!f.issue||states.slice(1,4).includes(r.status))&&(!f.q||JSON.stringify(Object.values(r)).toLowerCase().includes(f.q.trim().toLowerCase()))
}
function newPinForm(form){
 const point={}
 node(form,'h3','ปักตำแหน่งบนผัง 2D · '+name(plan))
 const place=node(form,'div',null,'newPosition'),img=node(place,'img'),dot=node(place,'i','＋')
 dot.hidden=true;img.alt='แตะเพื่อปักตำแหน่ง';img.draggable=false
 img.src=$('#plane img').src
 img.onclick=e=>{
  const b=img.getBoundingClientRect(),x=(e.clientX-b.left)/b.width,y=(e.clientY-b.top)/b.height
  point.point={plan,x,y};dot.hidden=false;dot.style.left=x*100+'%';dot.style.top=y*100+'%'
 }
 return point
}
function estimate(r){
 if(!validPin(r))return {}
 // ISMS-original-clean.png is square. Court edges at x=347,703 and
 // the threshold / main gate at y=615,1034 on the 1536px reference.
 if(r.plan==='clean-site-plan-01')return {x:14.5+(r.x*1536-525)*29/356,z:30.096+(r.y*1536-615)*34.004/419}
 return {x:14.5+(r.x*1094-331)*29/317,z:30.096+(r.y*1143-544)*34.004/370}
}
function positionState(p){
 return p.confirmed?'ยืนยันตำแหน่งติดตั้ง 3D แล้ว':Number.isFinite(p.x)?'ตำแหน่งประมาณการจาก 2D':'ยังไม่ได้กำหนดตำแหน่ง'
}
function marker3d(r,key){
 const t=get('Types',r.type),inferred=autoSymbol(t)
 const symbol=equipmentSymbol(r)?.value||t.icon||(inferred!=='other'?inferred:get('Categories',t.category).icon||autoSymbol(r))
 const camera=isCamera(r,t,symbol)
 const shape=camera?'camera':symbol==='water'?'pipe':symbol==='electric'?'panel':Object.hasOwn(dimensions,symbol)?symbol:'other'
 const [width,length,sizeY]=dimensions[shape]
 const label=camera?(String(r.id).match(/\d+$/)?.[0]?.slice(-3)||String(r.id).slice(0,4)):symbolMap.get(symbol)||'◇'
 const setting=db.Settings.find(s=>s.name==='equipment-3d:'+r.id)
 let raw={}
 try{raw=typeof setting?.value==='object'?setting.value:JSON.parse(setting?.value||'{}')}catch{raw=null}
 const unreadable=!!setting&&(!raw||!raw.plan||typeof raw!=='object')
 if(unreadable)raw={}
 const base={key,label,camera,color:pinColor(r,camera),shape,...estimate(r),mode:defaultMode(shape),width,length,sizeY,
  depth:.35,ground:0,lidX:0,lidZ:0,lidY:0,height:camera?3:1.2,normal:null,manual:false,hidden:false,confirmed:false,yaw:0,tilt:15}
 const p={...base}
 const normal=Array.isArray(raw.normal)&&raw.normal.length===3&&raw.normal.every(Number.isFinite)&&Math.abs(Math.hypot(...raw.normal)-1)<.001
 const valid=[raw.x,raw.z,raw.height].every(Number.isFinite)&&(normal||raw.manual===true)
 if(!raw.plan||!r.plan||raw.plan===r.plan){
  for(const k of ['yaw','tilt','height','ground','depth','lidX','lidZ','lidY','width','length','sizeY'])
   if(Number.isFinite(raw[k]))p[k]=raw[k]
  if(Object.hasOwn(mounts,raw.mode))p.mode=raw.mode
  else if(valid)p.mode=normal?'surface':'free'
  if(valid)Object.assign(p,{x:raw.x,z:raw.z,normal:normal?raw.normal:null,manual:!normal,confirmed:true})
  p.hidden=raw.hidden===true
 }
 const blocked=unreadable||!valid&&(raw.x!=null||raw.z!=null)||!!(raw.plan&&r.plan&&raw.plan!==r.plan)
 if(blocked)p.hidden=true
 return {r,raw,blocked,plan:r.plan||raw.plan,base,setting,p,original:{...p}}
}
function button(parent,label,fn,cls){
 const b=node(parent,'button',label,cls);b.type='button';b.onclick=fn;return b
}
function attrs(el,props){for(const [k,v] of Object.entries(props))el.setAttribute(k,v);return el}
async function renderPlan(){
 document.body.classList.add('in3d')
 const three=page===6,rows=db[E].map(marker3d).filter(a=>!a.r.review)
 const plans=options('Plans')
 if(!plans.some(([id])=>id===plan))plan=plans[0]?.[0]||''
 const top=node(main,'section',null,'planTop'),panel=node(main,'section',null,'assetPanel'),stage=node(main,'section',null,'assetStage')
 const {sheet,c,z,t,status,q,types,actions}=planFilters(top,filter.category,filter.zone,plan)
 const tools=node(stage,'div',null,'assetTools')
 let selected,shown=[],mapView,icons=true
 const head=node(panel,'div',null,'assetHead')
 const count=node(head,'b'),back=node(head,'a','ชมศาลเจ้า');back.href='/kongmakkn3d/'
 const pick=attrs(select(panel,[],'','เลือกอุปกรณ์'),{'aria-label':'เลือกอุปกรณ์'})
 const info=node(panel,'section',null,'assetInfo'),list=node(panel,'div',null,'registry')
 const ctx={stage,tools,panel,actions,info,select:choose,sync,get active(){return selected},get icons(){return icons}}
 dispose3d=()=>{mapView?.destroy();document.body.classList.remove('in3d');dispose3d=null}
 btn(actions,'ล้างตัวกรอง',()=>go(page))
 const hide=button(actions,'ซ่อนไอคอน',()=>{icons=!icons;hide.textContent=icons?'ซ่อนไอคอน':'แสดงไอคอน';draw()})
 btn(actions,'แบบแปลนระบบ',()=>{dialog('คลังแบบแปลน');planLinks(modal)})
 const add=admin&&!three?btn(actions,'＋ เพิ่มอุปกรณ์',()=>edit(E,{}, {category:c.value,type:t.value,zone:z.value}),'active'):null
 if(!plan){node(stage,'p','กรุณาเพิ่มผังในหน้าตั้งค่า');if(add)add.disabled=true;return}
 function draw(){
  mapView?.draw(shown)
 }
 function choose(a,focus=false){
  if(selected!==a&&selected)selected.p={...selected.original}
  selected=a;focusId=a?.r.id||'';pick.value=focusId
  info.replaceChildren()
  for(const item of list.children)item.classList.toggle('selected',item.dataset.id===focusId)
  if(!a)node(info,'div',!c.value?'เลือกระบบเพื่อดูอุปกรณ์บนผัง':shown.length?'เลือกจากรายการหรือแตะสัญลักษณ์บนผัง':'ไม่พบอุปกรณ์ตามตัวกรอง','emptyPlan')
  else{
   const {r,p}=a
   const h=node(info,'div',null,'assetHead')
   node(h,'strong',r.name||r.id)
   attrs(button(h,'×',()=>choose()),{'aria-label':'ปิดรายละเอียด'})
   node(info,'div',[r.id,name(r.type),r.status].filter(Boolean).join(' · '),'assetHint')
   node(info,'div',[r.brand,r.model,r.location].filter(Boolean).join(' · '))
   node(info,'div',positionState(a.original),'mountStatus')
   btn(info,'รายละเอียด',()=>details(r),'active')
   panel.scrollTop=0
  }
  mapView.select(a,focus);draw()
 }
 function sync(){
  Object.assign(filter,{category:c.value,zone:z.value,type:t.value,status:status.value,q:q.value})
  shown=rows.filter(a=>matches(a.r)&&(!a.plan||a.plan===plan))
  count.textContent='อุปกรณ์ · '+shown.length+' รายการ'
  pick.disabled=!shown.length;hide.disabled=!shown.length
  if(add)add.disabled=!c.value||c.value===':all'||!!placing
  list.replaceChildren();pick.options.length=1
  for(const a of shown){
   const {r}=a
   pick.add(new Option(r.id+' · '+r.name,r.id))
   const item=button(list,'',()=>choose(a,true))
   item.dataset.id=r.id
   const dot=node(item,'span',a.p.label);dot.style.background=a.p.color
   const text=node(item,'div',r.name||r.id)
   node(text,'small',(a.p.hidden?'ซ่อนใน 3D · ':'')+positionState(a.original))
  }
  choose(shown.find(a=>a.r.id===focusId))
 }
 if(!three)for(const el of [sheet,c,z,t,status,q,pick])el.disabled=true
 mapView=three?create3D(ctx):await create2D(ctx)
 if(!main.contains(stage)){mapView.destroy();return}
 for(const el of [sheet,c,z,t,status,q])el.disabled=false
 pick.onchange=()=>choose(shown.find(a=>a.r.id===pick.value),true)
 sheet.onchange=()=>run(()=>{plan=sheet.value;placing='';return render()})
 c.onchange=()=>{types(true);sync()}
 t.onchange=status.onchange=z.onchange=q.oninput=sync
 sync()
}
async function create2D(ctx){
 const {stage,tools,info}=ctx
 let x=0,y=0,w=0,h=0,scale=1,draft,items=[]
 const box=node(stage,'div');box.id='map'
 const plane=node(box,'div');plane.id='plane'
 const img=node(plane,'img');img.alt='ผังอาคาร';img.draggable=false
 img.src=await api('file',{table:'Plans',id:plan});await img.decode()
 const svg=document.createElementNS('http://www.w3.org/2000/svg','svg');plane.append(svg)
 svg.setAttribute('viewBox','0 0 1000 1000');svg.setAttribute('preserveAspectRatio','none')
 for(const a of db.Areas.filter(a=>a.plan===plan)){
  const poly=document.createElementNS(svg.namespaceURI,'polygon')
  poly.setAttribute('points',a.points.map(([u,v])=>[u*1000,v*1000].join(',')).join(' '))
  poly.onclick=()=>{if(!placing)run(()=>details(a,true))};svg.append(poly)
 }
 const layer=node(box,'div')
 function pin(a,pos){
  const b=button(layer,a?a.p.label:'＋',()=>{if(!placing&&a)ctx.select(a)},'pin')
  b.style.left=x+pos.x*w*scale+'px';b.style.top=y+pos.y*h*scale+'px'
  b.style.backgroundColor=a?.p.color||'#822737'
  if(a?.p.camera){b.classList.add('camera-pin');b.style.background='transparent';b.style.color=a.p.color
   b.innerHTML='<svg viewBox="0 0 28 26" aria-hidden="true"><path fill="currentColor" stroke="white" d="M2 2h17v12H2zM19 5l7-3v12l-7-3z"/><rect x="4" y="13" width="19" height="12" rx="3" fill="currentColor" stroke="white"/><text x="13" y="22" fill="white" font-size="10" text-anchor="middle"></text></svg>'
   b.querySelector('text').textContent=a.p.label
  }
  b.style.transform='translate(-50%,-50%) scale('+Math.max(.75,Math.min(1.4,scale*.7))+')'
  b.title=a?.r.name||'ตำแหน่งใหม่'
  if(placing)b.style.pointerEvents='none'
  if(a&&a===ctx.active)b.style.outline='3px solid #f6ae19'
 }
 function draw(rows=items){
  items=rows;plane.style.transform='translate('+x+'px,'+y+'px) scale('+scale+')'
  layer.replaceChildren()
  if(ctx.icons)for(const a of rows)if(validPin(a.r))pin(a,a.r)
  if(draft)pin(null,draft)
 }
 function fit(){
  const r=img.naturalWidth/img.naturalHeight
  w=Math.min(box.clientWidth,Math.max(1,box.clientHeight-52)*r);h=w/r
  x=(box.clientWidth-w)/2;y=(box.clientHeight-h-48)/2;scale=1
  plane.style.width=w+'px';draw()
 }
 const ro=new ResizeObserver(fit);ro.observe(box);fit()
 function zoom(n,a=box.clientWidth/2,b=box.clientHeight/2){
  const next=Math.max(.4,Math.min(n,12))
  x=a-(a-x)*next/scale;y=b-(b-y)*next/scale;scale=next;draw()
 }
 button(tools,'คืนมุมมอง',fit)
 button(tools,'−',()=>zoom(scale/1.3));button(tools,'+',()=>zoom(scale*1.3))
 const points=new Map()
 let moved=false
 function pos(e){const rect=box.getBoundingClientRect();return [e.clientX-rect.left,e.clientY-rect.top]}
 const distance=()=>{const [a,b]=points.values();return Math.hypot(a[0]-b[0],a[1]-b[1])||1}
 box.onwheel=e=>{e.preventDefault();zoom(scale*(e.deltaY<0?1.16:1/1.16),...pos(e))}
 box.onpointerdown=e=>{
  if(e.target.closest('button')||!placing&&e.target.closest('polygon'))return
  box.setPointerCapture(e.pointerId);points.set(e.pointerId,pos(e));moved=points.size>1
 }
 box.onpointermove=e=>{
  if(!points.has(e.pointerId))return
  const a=points.get(e.pointerId),b=pos(e),n=points.size===2?distance():0
  if(!moved&&Math.hypot(a[0]-b[0],a[1]-b[1])<4)return
  moved=true;points.set(e.pointerId,b)
  if(n)zoom(scale*distance()/n,...b)
  else{x+=b[0]-a[0];y+=b[1]-a[1];draw()}
 }
 box.onpointercancel=e=>points.delete(e.pointerId)
 box.onpointerup=e=>{
  if(points.delete(e.pointerId)&&placing&&!moved){
   const [a,b]=pos(e),u=(a-x)/(w*scale),v=(b-y)/(h*scale)
   if(u>=0&&v>=0&&u<=1&&v<=1){draft={plan,x:u,y:v};draw()}
  }
 }
 return {draw,destroy:()=>ro.disconnect(),select(a,focus){
  if(a&&focus&&validPin(a.r)){x=box.clientWidth/2-a.r.x*w*scale;y=(box.clientHeight-48)/2-a.r.y*h*scale}
  if(!admin)return
  if(placing&&placing!==a?.r.id){placing='';draft=null}
  if(!a)return
  if(!placing){button(info,validPin(a.r)?'ย้ายหมุด 2D':'ปักหมุด 2D',()=>{placing=a.r.id;ctx.select(a)});return}
  node(info,'p','แตะจุดใหม่บนผัง แล้วกดยืนยัน')
  btn(info,'ยืนยันตำแหน่ง',()=>{if(!draft)throw Error('เลือกจุดก่อน');return save(E,a.r,draft)},'active')
  button(info,'ยกเลิก',()=>{placing='';draft=null;ctx.select(a)})
 }}
}
function create3D(ctx){
 const {stage,tools,info}=ctx
 const frame=node(stage,'iframe');frame.title='ผังอุปกรณ์ 3D'
 const progress=node(stage,'div','กำลังเปิดผัง 3D…','assetProgress')
 const timer=setTimeout(()=>{progress.textContent='ยังโหลดโมเดลไม่เสร็จ ลองโหลดใหม่หรือกลับผัง 2D'},90000)
 let items=[],ready=false,moving='',aiming=false,xray=false,request=0,step=.05,probe=false,failed=false
 let update=()=>{},editor,dirty=false
 const active=()=>ctx.active?.p
 const visible=a=>!a.p.hidden&&Number.isFinite(a.p.x)&&Number.isFinite(a.p.z)
 function send(kind='draw'){
  if(!ready)return
  const p=active()
  frame.contentWindow.postMessage({channel:'isms-plan-1',kind,request,icons:ctx.icons,xray,
   active:p?.key??-1,moving:!!moving,mode:moving,manual:moving==='free',level:p?.height,aiming,
   items:kind==='draw'?items.filter(visible).map(a=>({...a.p,probe:a.p===p&&probe})):undefined},location.origin)
 }
 function draw(rows=items){items=rows;send()}
 function checkGround(){
  const p=active()
  failed=false;request++
  probe=!!p&&!p.hidden&&Number.isFinite(p.x)&&['floor','underground'].includes(p.mode)
 }
 for(const [cmd,text] of [['home','มุมบน'],['orbit','มุมเฉียง'],['roof','หลังคา'],['minus','−'],['plus','+']])
  button(tools,text,()=>send(cmd))
 const under=button(ctx.actions,'แสดงอุปกรณ์ใต้ดิน',()=>{
  xray=!xray;under.classList.toggle('active',xray);under.setAttribute('aria-pressed',String(xray));draw()
 })
 under.setAttribute('aria-pressed','false')
 function receive(e){
  if(e.origin!==location.origin||e.source!==frame.contentWindow||e.data?.channel!=='isms-view-1'||!db)return
  const d=e.data
  if(d.kind==='ready'){ready=true;clearTimeout(timer);progress.hidden=true;draw();update();return}
  if(!ready||busy&&d.kind!=='ground')return
  const a=items.find(v=>v.p.key===d.key)
  if(!a||!visible(a)&&a!==ctx.active)return
  if(d.kind==='select'&&!moving&&a!==ctx.active){ctx.select(a);return}
  if(a!==ctx.active)return
  const p=a.p
  if(d.kind==='ground'&&probe&&request===d.request){
   probe=false;failed=![d.ground,d.lidY].every(Number.isFinite)
   if(!failed){p.ground=d.ground;p.lidY=d.lidY;align(p)}
   update();draw();return
  }
  if(!admin)return
  if(d.kind==='rotate'&&aiming&&p.camera&&!moving&&[d.yaw,d.tilt].every(Number.isFinite)){
   p.yaw=(Math.round(d.yaw)%360+360)%360;p.tilt=Math.max(-80,Math.min(90,Math.round(d.tilt)))
   change();return
  }
  if(!moving||d.request!=null&&request!==d.request)return
  if(d.kind==='miss'){msg.textContent='ไม่พบพื้นหรือผิวติดตั้ง ลองเปลี่ยนมุมมองแล้วแตะอีกครั้ง';return}
  if(d.kind!=='mount'||![d.x,d.z].every(Number.isFinite))return
  if(moving==='lid'){
   p.lidX=d.x-p.x;p.lidZ=d.z-p.z
  }else{
   if(moving==='surface'){
    if(!Array.isArray(d.normal)||d.normal.length!==3||!d.normal.every(Number.isFinite)||Math.abs(Math.hypot(...d.normal)-1)>.001||!Number.isFinite(d.height))return
    const [nx,,nz]=d.normal
    if(p.camera&&Math.hypot(nx,nz)>.6)p.yaw=(Math.round(Math.atan2(nx,-nz)*180/Math.PI)+360)%360
    p.normal=d.normal;p.height=d.height
   }else p.normal=null
   p.x=d.x;p.z=d.z;p.manual=!p.normal;p.hidden=false
  }
  moving='';dirty=true;checkGround();controls(a);draw()
  msg.textContent='ตรวจตำแหน่งแล้วกดบันทึก 3D'
 }
 function align(p){
  if(p.mode==='floor')p.height=p.ground+p.sizeY/2
  if(p.mode==='underground')p.height=p.ground-p.depth-p.sizeY/2
 }
 function change(ground=false){
  const p=active()
  dirty=true
  if(ground)checkGround()
  align(p);update();draw()
 }
 async function persist(a,hide=false){
  if(!admin||!ready||a!==ctx.active||probe||failed||moving)return
  const p=hide?a.original:a.p,r=a.r
  if(!hide&&(!visible(a)||p.mode==='surface'&&!p.normal))throw Error('เลือกผิวติดตั้งก่อนบันทึก')
  const pose={...a.raw,plan,hidden:hide,version:4,shape:p.shape,mode:p.mode,confirmed:!hide||p.confirmed}
  for(const k of ['yaw','tilt','height','width','length','sizeY','depth','ground','lidX','lidZ','lidY'])pose[k]=p[k]
  if(pose.confirmed)Object.assign(pose,{x:p.x,z:p.z,normal:p.normal,manual:!p.normal})
  const name='equipment-3d:'+r.id,value=JSON.stringify(pose)
  const fresh=await api('list')
  if(fresh.role!=='admin')throw Error('สิทธิ์ผู้ดูแลหมดอายุ')
  const records=fresh.Settings.filter(s=>s.name===name)
  if(records.length>1||records[0]?.rev!==a.setting?.rev||records[0]?.id!==a.setting?.id)throw Error('มีข้อมูลใหม่ กรุณาโหลดใหม่ก่อนบันทึก')
  await api('save',{table:'Settings',id:a.setting?.id,rev:a.setting?.rev,data:{name,value}})
  const latest=await api('list'),saved=latest.Settings.find(s=>s.name===name)
  if(!saved||saved.value!==value)throw Error('ยังตรวจยืนยันการบันทึกไม่ได้ กรุณาโหลดใหม่')
  db.Settings=latest.Settings
  a.setting=saved;a.raw=pose;p.hidden=hide;p.confirmed=pose.confirmed;p.manual=pose.manual===true
  a.p={...p};a.original={...p};ctx.sync()
  msg.textContent='บันทึกตำแหน่ง 3D แล้ว'
 }
 function controls(a){
  const p=a.p,placed=visible(a),under=p.mode==='underground',surface=p.mode==='surface',ground=under||p.mode==='floor'
  editor.replaceChildren()
  const live=node(editor,'div',null,'measure')
  const outputs=[]
  let save,move
  update=()=>{
   live.textContent=probe?'กำลังตรวจระดับพื้น…':failed?'ไม่พบพื้นบริเวณนี้ กรุณาเลือกตำแหน่งใหม่':!visible(a)?'ยังไม่แสดงบนผัง':[
    'X '+p.x.toFixed(2),'Y '+p.height.toFixed(2),'Z '+p.z.toFixed(2),ground?'พื้น '+p.ground.toFixed(2):'',
    under?'ลึก '+p.depth.toFixed(2):'',[p.width,p.length,p.sizeY].map(n=>+n.toFixed(3)).join(' × ')+' ม.',p.yaw.toFixed(1)+'°'
   ].filter(Boolean).join(' · ')
   for(const fn of outputs)fn()
   if(save)save.disabled=!ready||!visible(a)||!!moving||probe||failed||surface&&!p.normal||!dirty&&p.confirmed
   if(move)move.disabled=!ready
  }
  if(!admin){update();return}
  const field=node(editor,'label','การติดตั้ง','modeField')
  const mode=select(field,Object.entries(mounts),p.mode);mode.options[0].remove()
  mode.setAttribute('aria-label','การติดตั้ง')
  mode.onchange=()=>{
   p.mode=mode.value;p.normal=null;p.manual=!!placed&&!['surface'].includes(p.mode)
   moving='';aiming=false;dirty=true
   checkGround();controls(a);draw()
  }
  const row=node(editor,'div',null,'editButtons')
  function start(kind){
   moving=kind;aiming=false;request++;probe=false;controls(a);draw()
  }
  if(moving){
   node(editor,'p',moving==='surface'?'แตะผนัง เสา หรือเพดาน หรือลากหมุดไปยังผิวติดตั้ง':moving==='lid'?'แตะจุดวางฝาบนผิวพื้น':'ลากหมุดหรือแตะตำแหน่งบนผัง')
   button(row,'ยกเลิกการย้าย',()=>{moving='';checkGround();controls(a);draw()})
  }else{
   move=button(row,placed?'ย้ายตำแหน่ง':'วางใน 3D',()=>start(p.mode))
   if(placed&&under)button(row,'วางฝาบนพื้น',()=>start('lid'))
   if(placed&&p.camera){
    button(row,aiming?'ล็อกมุม':'ปรับมุม',()=>{aiming=!aiming;controls(a);draw()},aiming?'active':'')
    if(aiming)node(editor,'p','ลากกล้องหรือไอคอนเพื่อปรับทิศและมุมก้ม')
   }
   if(p.hidden)button(row,'แสดงอีกครั้ง',()=>{p.hidden=false;dirty=true;checkGround();controls(a);draw()})
  }
  const foot=node(editor,'div',null,'editButtons')
  save=btn(foot,'บันทึก 3D',()=>persist(a),'active')
  button(foot,'คืนค่า',()=>{a.p={...a.original};ctx.select(a)})
  button(foot,'ยกเลิก',()=>ctx.select())
  if(!placed||moving){update();return}
  const steps=node(editor,'div',null,'editButtons')
  node(steps,'span','ระยะขยับ')
  for(const n of [.05,.1])button(steps,n.toFixed(2)+' ม.',()=>{step=n;controls(a)},step===n?'active':'')
  function number(parent,k,title,min,max,delta=step){
   const l=node(parent,'label',title,'fine'),input=node(l,'input')
   Object.assign(input,{type:'number',min,max,step:'any',inputMode:'decimal'})
   input.setAttribute('aria-label',title)
   outputs.push(()=>{input.value=String(+p[k].toFixed(4))})
   const set=v=>{
    if(!Number.isFinite(v)){update();return}
    p[k]=k==='yaw'?(v%360+360)%360:Math.max(min,Math.min(max,v))
    change(['x','z','lidX','lidZ'].includes(k))
   }
   input.onchange=()=>set(input.valueAsNumber)
   for(const [label,d] of [['−',-delta],['+',delta]])attrs(button(l,label,()=>set(p[k]+d)),{'aria-label':title+' '+label})
  }
  if(surface){
   if(p.normal){
    // Adjust along the tangent plane, retaining the wall or ceiling anchor.
    const tangent=Math.abs(p.normal[1])>.98?[1,0,0]:[p.normal[2],0,-p.normal[0]]
    const n=Math.hypot(...tangent),[u,v,w]=tangent.map(t=>t/n),[a,b,c]=p.normal
    for(const [title,vec] of [['ขนานผิว',[u,v,w]],['ตามแนวตั้ง',[w*b-v*c,u*c-w*a,v*a-u*b]]]){
     const line=node(editor,'div',title,'editButtons')
     for(const s of [-1,1])button(line,s<0?'−':'+',()=>{p.x+=s*step*vec[0];p.height+=s*step*vec[1];p.z+=s*step*vec[2];change()})
    }
   }else node(editor,'p','เลือกย้ายตำแหน่งแล้วแตะผิวติดตั้ง')
  }else{
   number(editor,'x','X (ม.)',-150,150);number(editor,'z','Z (ม.)',-150,150)
   if(!ground)number(editor,'height','Y สูง (ม.)',-50,100)
   if(under){
    number(editor,'depth','ความลึก (ม.)',.01,50)
    node(editor,'div','วัดจากพื้นถึงด้านบนอุปกรณ์','assetHint')
    const lid=node(editor,'details');node(lid,'summary','ตำแหน่งฝาเทียบกับตัวถัง')
    number(lid,'lidX','เลื่อน X',-30,30);number(lid,'lidZ','เลื่อน Z',-30,30)
   }
  }
  number(editor,'yaw','หมุน (°)',0,360,5)
  if(p.camera)number(editor,'tilt','ก้ม (°)',-80,90,5)
  const size=node(editor,'details');node(size,'summary','ขนาดอุปกรณ์ (เมตร)')
  const scaling=node(size,'div',null,'editButtons')
  for(const f of [.9,1.1])button(scaling,f<1?'−10%':'+10%',()=>{
   const next=[p.width*f,p.length*f,p.sizeY*f]
   if(next.every(n=>n>=.01&&n<=100)){[p.width,p.length,p.sizeY]=next;change()}
  })
  button(scaling,'ขนาดมาตรฐาน',()=>{[p.width,p.length,p.sizeY]=dimensions[p.shape];change()})
  number(size,'width','กว้าง',.01,100);number(size,'length','ยาว',.01,100);number(size,'sizeY','สูง',.01,100)
  if(validPin(a.r))button(editor,'ใช้ตำแหน่ง 2D',()=>{
   Object.assign(p,estimate(a.r),{normal:null,manual:false})
   checkGround();dirty=true;controls(a);draw()
  })
  if(!a.original.hidden)btn(editor,'ซ่อนจาก 3D',()=>{if(confirm('ซ่อนอุปกรณ์นี้เฉพาะบนผัง 3D หรือไม่'))return persist(a,true)})
  update()
 }
 window.addEventListener('message',receive)
 frame.src='/kongmakkn3d/dist/index.html?utilities=1&v=400#site'
 return {draw,destroy(){clearTimeout(timer);window.removeEventListener('message',receive);frame.remove()},select(a,focus){
  request++;dirty=false;moving='';aiming=false;probe=failed=false;update=()=>{}
  if(!a)return
  if(a.blocked){node(info,'p','ตรวจสอบผังหรือข้อมูล 3D เดิมก่อนแก้ไข เพื่อป้องกันการเขียนทับ');return}
  if(visible(a)){
   button(info,'ดูใกล้',()=>send('focus'));button(info,'มองตรง',()=>send('front'))
   if(focus){draw();send('focus')}
  }
  editor=node(info,'div',null,'placement')
  if(!a.p.confirmed)checkGround()
  controls(a)
 }}
}
