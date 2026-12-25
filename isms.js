// Configure in the private staging copy only.
const maintenanceURL=''
const endpoint='https://script.google.com/macros/s/AKfycbz4KwNdce7DCXfdBx_fFi6WCmmLUZ8WmQp-KvCcZZP38RSs9vOOJRHQpqSffD03Gijp/exec'
const $=s=>document.querySelector(s),main=$('main'),modal=$('dialog'),msg=$('#msg')
const E='Equipment',R='EquipmentRelations',D='DocumentLinks',F='FieldDefinitions'
const states=['ปกติ','ชำรุด','รอแก้ไข','อยู่ระหว่างซ่อม','ไม่ใช้งาน','ยังไม่ตรวจสอบ']
const views=['ภาพรวม','ผัง','รายการ','เอกสาร','ประวัติ','ตั้งค่า']
const forms={
 Equipment:'name type brand model quantity unit location building zone area installed status notes assetId assetName angle',
 status:'status found issue resolution',Categories:'name icon disabled',Types:'name category icon disabled',
 FieldDefinitions:'name type kind choices unit order required disabled',Plans:'name',Areas:'name plan points',
 EquipmentRelations:'source kind target',Attachments:'equipment name',DocumentLinks:'name source viewer',Settings:'name value'}
const labels='name ชื่อ type ประเภท brand ยี่ห้อ model รุ่น quantity จำนวน unit หน่วย location ตำแหน่ง building อาคาร zone เขต area พื้นที่ installed วันที่ติดตั้ง status สถานะ notes หมายเหตุ assetId รหัสทรัพย์สิน assetName ชื่อทะเบียน angle มุม found วันที่พบ issue อาการ resolution การแก้ไข icon สัญลักษณ์ disabled ปิดใช้ category หมวด kind ชนิด choices ตัวเลือก(คั่นด้วย|) order ลำดับ required บังคับ plan ผัง points จุดขอบเขต source ต้นทาง target ปลายทาง equipment อุปกรณ์ viewer แบบ value ค่า'.split(' ')
const title=k=>labels[labels.indexOf(k)+1]||k
let db,admin,page=0,filter={},plan='',focusId='',placing='',busy=false
function node(parent,tag,text,cls){
 const el=document.createElement(tag)
 if(text!=null)el.textContent=text
 if(cls)el.className=cls
 parent.append(el);return el
}
async function run(fn){
 if(busy)return
 busy=true;document.body.classList.add('busy');msg.textContent='กำลังดำเนินการ…'
 try{await fn();if(msg.textContent==='กำลังดำเนินการ…')msg.textContent='พร้อมใช้งาน'}
 catch(e){msg.textContent=e.message;if(modal.open)node(modal,'p',e.message)}
 finally{busy=false;document.body.classList.remove('busy')}
}
function btn(p,t,fn,cls){const b=node(p,'button',t,cls);b.type='button';b.onclick=()=>run(fn);return b}
function dialog(t){modal.replaceChildren();btn(modal,'ปิด ×',()=>modal.close());node(modal,'h2',t);if(!modal.open)modal.showModal()}
async function api(action,args={}){
 const token=sessionStorage.getItem('portalToken')
 if(!token)throw Error('กรุณาเข้าสู่ระบบส่วนกลางในแท็บนี้ก่อน')
 if(!endpoint)throw Error('ยังไม่ได้ตั้งค่า Apps Script สำหรับทดสอบ')
 const res=await fetch(endpoint,{method:'POST',credentials:'omit',body:JSON.stringify({action,token,...args})})
 const j=await res.json()
 if(!j.ok)throw Error('ทำรายการไม่ได้ · '+j.error+' กรุณาตรวจข้อมูลหรือโหลดใหม่')
 return j.result
}
const get=(k,id)=>db[k].find(x=>x.id===id)||{}
const name=id=>[...db.Equipment,...db.Areas,...db.Types,...db.Categories,...db.Plans].find(x=>x.id===id)?.name||id
const options=k=>db[k].filter(r=>!r.review).map(r=>[r.id,r.name])
function select(p,arr,v='',hint='เลือก'){
 const s=node(p,'select');s.add(new Option(hint,''))
 for(const a of arr){let [id,t]=Array.isArray(a)?a:[a,a];s.add(new Option(t,id))}
 s.value=v;return s
}
async function refresh(){
 db=await api('list');admin=db.role==='admin'
 const nav=$('nav');nav.replaceChildren()
 views.forEach((v,i)=>{if(i<5||admin)btn(nav,v,()=>go(i))})
 btn(nav,'โหลดใหม่',refresh)
 btn(nav,'ออกจากระบบ',async()=>{const token=sessionStorage.getItem('portalToken');sessionStorage.removeItem('portalToken');loginGate();await portalApi('logout',token)})
 await render()
}
function go(i,f={}){modal.close();filter=f;page=i;focusId=placing='';return render()}
async function save(k,r,data,action='save',upload){
 await api(action,{table:k,id:r.id,rev:r.rev,data,upload})
 placing='';modal.close();await refresh();msg.textContent='บันทึกแล้ว'
}
function edit(k,r={},preset={},mode=k){
 dialog((r.id?'แก้ไข ':'เพิ่ม ')+mode)
 const form=node(modal,'form'),grid=node(form,'div',null,'grid'),inputs={},custom={}
 const choices={type:options('Types').filter(([id])=>id===r.type||!get('Types',id).disabled&&!get('Categories',get('Types',id).category).disabled),
 category:options('Categories'),plan:options('Plans'),area:options('Areas'),zone:[['indoor','ภายใน'],['outdoor','ภายนอก']],status:states,
 kind:k===F?['text','number','date','select','boolean']:['controls','power','water','connects','part-of','serves'],
 source:k===D?[...options(E),...options('Areas')]:options(E),target:options(E),equipment:options(E),
 viewer:['construcplan.html','electricity.html','water.html']}
 for(const key of forms[mode].split(' ')){
  const l=node(grid,'label',title(key)),v=r[key]??preset[key]??(key==='status'?states[5]:'')
  let el
  if(choices[key])el=select(l,choices[key],v)
  else{
   el=node(l,key==='points'?'textarea':'input')
   if(['disabled','required'].includes(key)){el.type='checkbox';el.checked=!!v}
   else if(key==='points'){el.placeholder='[[0,0],[1,0],[1,1]]';el.value=v?JSON.stringify(v):''}
   else{if(['found','installed'].includes(key))el.type='date';el.value=v}
  }
  el.name=key;inputs[key]=el
  el.required=['name','type','category','status','kind','plan','source','target','viewer','equipment','points'].includes(key)
 }
 if(k===R){
  inputs.kind.onchange=()=>{
   const old=inputs.target,l=old.parentNode;old.remove()
   const s=inputs.target=select(l,options(inputs.kind.value==='serves'?'Areas':E),r.target)
   s.multiple=!r.id;s.required=true
  };inputs.kind.onchange()
 }
 if(mode===E){
  const box=node(form,'div',null,'grid')
  inputs.type.onchange=()=>{
   box.replaceChildren()
   for(const key in custom)delete custom[key]
   for(const f of db[F].filter(x=>x.type===inputs.type.value&&!x.disabled).sort((a,b)=>a.order-b.order)){
    const l=node(box,'label',f.name+' '+(f.unit||'')),v=r.fields?.[f.id]||''
    const s=custom[f.id]=['select','boolean'].includes(f.kind)?select(l,f.kind==='boolean'?[['true','ใช่'],['false','ไม่']]:f.choices.split('|'),v):node(l,'input')
    if(s.tagName==='INPUT'){s.type=f.kind;s.step='any';s.value=v}
    s.required=f.required
   }
  };inputs.type.onchange()
 }
 let file
 if(!r.id&&['Attachments','Plans'].includes(k)){
  file=node(form,'input');file.type='file';file.required=true;file.accept='image/png,image/jpeg,image/webp'+(k==='Attachments'?',application/pdf':'')
 }
 node(form,'button','บันทึก').type='submit'
 form.onsubmit=e=>{e.preventDefault();run(async()=>{
  const data={}
  for(const [key,el] of Object.entries(inputs))data[key]=el.type==='checkbox'?el.checked:key==='points'?JSON.parse(el.value):el.value.trim()
  if(mode===E)data.fields=Object.fromEntries(Object.entries(custom).map(([id,s])=>[id,s.value]))
  let upload
  if(file){
   const f=file.files[0];if(f.size>4000000)throw Error('ไฟล์เกิน 4 MB')
   upload=await new Promise((ok,no)=>{const reader=new FileReader();reader.onerror=no;reader.onload=()=>ok({mime:f.type,body:reader.result.split(',')[1]});reader.readAsDataURL(f)})
  }
  if(k===R&&!r.id){
   for(const opt of Array.from(inputs.target.selectedOptions).filter(o=>o.value)){
    await api('save',{table:k,data:{...data,target:opt.value}});opt.remove()
   }
   modal.close();return refresh()
  }
  return save(k,r,data,mode==='status'?'status':'save',upload)
 })}
}
function manage(p,k,r){
 if(!admin||r.review)return
 btn(p,'แก้ไข',()=>edit(k,r));btn(p,'ลบ',()=>confirm('ยืนยันลบ '+(r.name||r.kind)+' ?')&&save(k,r,{},'delete'))
}
function docs(p,id){
 for(const d of db[D].filter(x=>!id||x.source===id)){
  const a=node(p,'article',name(d.source)+' · ')
  if(['construcplan.html','water.html','electricity.html'].includes(d.viewer))node(a,'a',d.name).href=d.viewer
  manage(a,D,d)
 }
 if(admin)btn(p,'+ เชื่อมแบบ',()=>edit(D,{}, {source:id}))
}
function details(r,area=false){
 dialog(r.name)
 const k=area?'Areas':E
 node(modal,'small',r.id).style.color='#555'
 manage(modal,k,r)
 if(area){
  for(const x of db[E].filter(x=>x.area===r.id||db[R].some(y=>y.source===x.id&&y.target===r.id)))btn(modal,x.name,()=>details(x))
 }else{
  if(r.cameraResolution)node(modal,'div','ความละเอียด · '+r.cameraResolution)
  if(admin||db.role==='operator')btn(modal,'เปลี่ยนสถานะ',()=>edit(E,r,{},'status'))
  if(admin)btn(modal,'ปัก / ย้าย',()=>locate(r,true))
  if(r.plan)btn(modal,'ดูบนผัง',()=>locate(r))
  if(admin&&r.plan)btn(modal,'ถอนหมุด',()=>save(E,r,{plan:'',x:null,y:null}))
  for(const key of forms.Equipment.split(' ').concat(['found','issue','resolution']))if(r[key])node(modal,'div',title(key)+' · '+(['area','type'].includes(key)?name(r[key]):r[key]))
  for(const [id,v] of Object.entries(r.fields||{})){const f=get(F,id);node(modal,'div',f.name+' · '+v+' '+(f.unit||''))}
  const repair=btn(modal,'แจ้งซ่อม',()=>{
   const url=new URL(maintenanceURL)
   url.search='';url.hash='';url.searchParams.set('assetId',r.assetId)
   window.open(url.href,'_blank','noopener,noreferrer')
  })
  repair.disabled=!r.assetId||!maintenanceURL.startsWith('https://')
  if(repair.disabled)node(modal,'div',r.assetId?'รอเปิดใช้การเลือกรหัสในระบบทรัพย์สิน':'ยังไม่มีรหัสทรัพย์สิน')
  node(modal,'h3','ความสัมพันธ์')
  if(admin)btn(modal,'+ เชื่อมอุปกรณ์',()=>edit(R,{}, {source:r.id}))
  for(const reverse of [false,true]){
   const seen=new Set([r.id]),queue=[[r.id,0]]
   for(const [id,depth] of queue)for(const rel of db[R]){
    if((reverse?rel.target:rel.source)!==id)continue
    const dest=reverse?rel.source:rel.target
    const a=node(modal,'article',(depth+1)+' · '+name(rel.source)+' → '+rel.kind+' → ')
    node(a,'span',name(rel.target))
    btn(a,'ดู '+name(dest),()=>rel.kind==='serves'?details(get('Areas',dest),true):details(get(E,dest)))
    if(!depth)manage(a,R,rel)
    if(!seen.has(dest)){seen.add(dest);queue.push([dest,depth+1])}
   }
  }
  node(modal,'h3','ไฟล์แนบ')
  for(const f of db.Attachments.filter(x=>x.equipment===r.id)){
   btn(modal,f.name,async()=>{
    const blob=await (await fetch(await api('file',{table:'Attachments',id:f.id}))).blob()
    const link=node(modal,'a','เปิด '+f.name);link.target='_blank';link.rel='noopener';link.href=URL.createObjectURL(blob)
    setTimeout(()=>URL.revokeObjectURL(link.href),120000)
   });manage(modal,'Attachments',f)
  }
  if(admin)btn(modal,'+ แนบไฟล์',()=>edit('Attachments',{}, {equipment:r.id}))
 }
 docs(modal,r.id)
}
function locate(r,move=false){modal.close();plan=r.plan||plan;focusId=r.id;placing=move?r.id:'';page=1;filter={};return render()}
function history(p){
 for(const h of db.History.slice().reverse()){
  const a=node(p,'details');node(a,'summary',h.time+' · '+h.actor+' · '+h.table+' · '+(h.row.name||h.row.kind))
  node(a,'pre',JSON.stringify({ก่อน:h.old,หลัง:h.row},null,2))
 }
}
async function render(){
 main.replaceChildren();node(main,'h2',views[page])
 const rows=db[E],cat=x=>get('Types',x.type).category
 if(page===0){
  const g=node(main,'div',null,'grid')
  function card(t,f,fn){node(btn(g,t,()=>go(2,f)),'strong',rows.filter(fn).length)}
  card('ทั้งหมด',{},()=>true);card('ต้องติดตาม',{issue:true},x=>states.slice(1,4).includes(x.status))
  for(const s of states)card(s,{status:s},x=>x.status===s)
  node(main,'h3','แยกหมวด')
  for(const c of db.Categories)card(c.name,{category:c.id},x=>cat(x)===c.id)
  node(main,'h3','อัปเดตล่าสุด')
  for(const x of rows.slice().sort((a,b)=>b.time.localeCompare(a.time)).slice(0,6))btn(main,x.name+' · '+x.status,()=>details(x))
 }else if(page===3)docs(main)
 else if(page===4)history(main)
 else if(page===5&&admin){
  for(const [k,t] of Object.entries({Categories:'หมวด',Types:'ประเภท',FieldDefinitions:'ช่องข้อมูล',Plans:'ผัง',Areas:'พื้นที่',Settings:'ค่าระบบ'})){
   const d=node(main,'details');node(d,'summary',t+' · '+db[k].length);btn(d,'+ '+t,()=>edit(k))
   for(const r of db[k])manage(node(d,'article',r.name+' '+(r.disabled?'(ปิด)':'')),k,r)
  }
 }else if(page===1||page===2){
  const q=node(main,'input');q.placeholder='ค้นหาอุปกรณ์';q.value=filter.q||''
  const s=select(main,states,filter.status,'ทุกสถานะ'),c=select(main,options('Categories'),filter.category,'ทุกหมวด'),z=select(main,[['indoor','ภายใน'],['outdoor','ภายนอก']],filter.zone,'ทุกเขต')
  btn(main,'ล้างตัวกรอง',()=>go(page))
  if(admin)btn(main,'+ อุปกรณ์',()=>edit(E))
  const count=node(main,'p'),box=node(main,'div')
  const paint=page===1?await map(box):list=>{box.replaceChildren();for(const r of list)btn(node(box,'article'),r.name+' · '+name(r.type)+' · '+r.status+' · '+(r.location||''),()=>details(r))}
  function update(){
   Object.assign(filter,{q:q.value,status:s.value,category:c.value,zone:z.value})
   const list=rows.filter(r=>(!filter.issue||states.slice(1,4).includes(r.status))&&(!s.value||s.value===r.status)&&(!z.value||z.value===r.zone)&&(!c.value||cat(r)===c.value)&&JSON.stringify(Object.values(r)).toLowerCase().includes(q.value.toLowerCase()))
   count.textContent=list.length+' รายการ'+(filter.issue?' · ต้องติดตาม':'');paint(list)
  }
  q.oninput=s.onchange=c.onchange=z.onchange=update;update()
 }
}
async function map(p){
 const available=db.Plans.filter(r=>!placing||!r.review)
 if(placing&&!available.length){
  node(p,'p','ผังตรวจสอบใช้ปักหมุดไม่ได้ กรุณาเพิ่มผังที่ตรวจแล้วในตั้งค่า')
  btn(p,'ยกเลิก',()=>go(2))
  return ()=>{}
 }
 if(!db.Plans.length){node(p,'p','ยังไม่มีผัง กรุณาเพิ่มภาพในตั้งค่า');return ()=>{}}
 if(!available.some(r=>r.id===plan))plan=available[0].id
 const review=get('Plans',plan).review
 const overlay=new Map(review?JSON.parse(review).map(([id,x,y])=>[id,{x,y}]):[])
 let showOverlay=true
 if(review){
  node(p,'article','ผังต้นฉบับสำหรับตรวจสอบ · หมุดเป็นพิกัดเดิม ยังไม่ได้ยืนยันตำแหน่ง')
  const toggle=btn(p,'ซ่อนหมุดเทียบภาพ',()=>{
   showOverlay=!showOverlay
   toggle.textContent=showOverlay?'ซ่อนหมุดเทียบภาพ':'แสดงหมุดเทียบภาพ'
   draw()
  })
 }
 const choose=select(p,available.map(r=>[r.id,r.name]),plan);choose.options[0].disabled=true
 choose.onchange=()=>run(()=>{plan=choose.value;return render()})
 let x=0,y=0,scale=1,draft,marker
 const zoom=(n,a=box.clientWidth/2,b=box.clientHeight/2)=>{
  const next=Math.max(.4,Math.min(n,10))
  x=a-(a-x)*next/scale;y=b-(b-y)*next/scale;scale=next;draw()
 }
 btn(p,'+',()=>zoom(scale*1.3));btn(p,'−',()=>zoom(scale/1.3))
 btn(p,'คืนมุมมอง',()=>{scale=1;x=y=0;draw()})
 if(placing){
  node(p,'b',' เลือกจุดสำหรับ '+name(placing))
  btn(p,'ยืนยันตำแหน่ง',()=>{if(!draft)throw Error('เลือกจุดก่อน');return save(E,get(E,placing),draft)})
  btn(p,'ยกเลิก',()=>go(2))
 }
 node(p,'p','เขียว ปกติ · น้ำเงิน กล้องภายนอก · แดง ชำรุด · ส้ม รอแก้ไข · เทา ซ่อม · ม่วง ไม่ใช้งาน · น้ำตาล ยังไม่ตรวจสอบ')
 const layers=new Set(),checks=node(p,'div')
 const box=node(p,'div');box.id='map'
 const plane=node(box,'div');plane.id='plane'
 const img=node(plane,'img')
 img.src=await api('file',{table:'Plans',id:plan});await img.decode()
 const w=Math.min(box.clientWidth,box.clientHeight*img.naturalWidth/img.naturalHeight),h=w*img.naturalHeight/img.naturalWidth
 plane.style.width=w+'px'
 const svg=document.createElementNS('http://www.w3.org/2000/svg','svg');plane.append(svg)
 svg.setAttribute('viewBox','0 0 1000 1000');svg.setAttribute('preserveAspectRatio','none')
 for(const a of db.Areas.filter(a=>a.plan===plan)){
  const poly=document.createElementNS(svg.namespaceURI,'polygon')
  poly.setAttribute('points',a.points.map(([u,v])=>[u*1000,v*1000].join(',')).join(' '))
  poly.onclick=()=>{if(!placing)details(a,true)};svg.append(poly)
  btn(p,a.name,()=>details(a,true))
 }
 const pins=node(box,'div')
 let list=[]
 function pin(parent,r,t,color,position=r){
  const b=btn(parent,t,()=>details(r),'pin');b.style.left=x+position.x*w*scale+'px';b.style.top=y+position.y*h*scale+'px';b.style.background=color
  b.title=r.name||'';if(placing)b.style.pointerEvents='none'
  if(r.id===focusId)b.style.outline='4px solid gold'
  return b
 }
 function draw(){
  plane.style.transform='translate('+x+'px,'+y+'px) scale('+scale+')'
  pins.replaceChildren()
  for(const r of list){
   const t=get('Types',r.type)
   const pos=review?overlay.get(r.id):r.plan===plan?r:null
   if(!pos||layers.has(t.category)||review&&!showOverlay)continue
   const camera=['cat0t0','cat0t1'].includes(r.type)
   const color=camera&&r.zone==='outdoor'&&r.status===states[0]?'#1760a7':['#187347','#c13136','#bd5500','#666','#77528c','#805637'][states.indexOf(r.status)]
   pin(pins,r,camera?(r.id.match(/\d+$/)?.[0]||r.id.slice(0,4)):t.icon||get('Categories',t.category).icon||t.name.slice(0,3),color,pos)
  }
  if(draft)pin(pins,draft,'＋','#222')
 }
 for(const cat of db.Categories){
  const b=btn(checks,cat.name,()=>{if(layers.has(cat.id))layers.delete(cat.id);else layers.add(cat.id);b.classList.toggle('active');draw()},'active')
 }
 const points=new Map()
 let moved=false
 function pos(e){const rect=box.getBoundingClientRect();return [e.clientX-rect.left,e.clientY-rect.top]}
 const distance=()=>{const [a,b]=points.values();return Math.hypot(a[0]-b[0],a[1]-b[1])||1}
 box.onpointerdown=e=>{
  if(e.target.closest('button'))return
  if(e.target===box||placing||e.target===svg)box.setPointerCapture(e.pointerId)
  points.set(e.pointerId,pos(e));moved=points.size>1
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
 return rows=>{list=rows;draw()}
}
const portalEndpoint='https://script.google.com/macros/s/AKfycbx4wGnwlQ2gzEWMRCTBP5okWP_X3gyTGmoM92XvorWOXtxkkwrsSo4k8Kr5me88MUQR3Q/exec'
async function portalApi(action,...args){
 const res=await fetch(portalEndpoint,{method:'POST',credentials:'omit',headers:{'Content-Type':'text/plain'},body:JSON.stringify({action,args})})
 const j=await res.json();if(j.ok!==true)throw Error('ตรวจสอบสิทธิ์ไม่สำเร็จ');return j.result
}
function loginGate(){
 db=null;admin=false;main.replaceChildren();$('nav').replaceChildren()
 const panel=node(main,'article');node(panel,'h2','เข้าสู่ระบบ ISMS');node(panel,'p','ใช้รหัสผ่าน Admin ส่วนกลาง')
 const form=node(panel,'form'),label=node(form,'label','รหัสผ่านกลาง'),input=node(label,'input')
 input.type='password';input.required=true;input.autocomplete='current-password'
 node(form,'button','เข้าสู่ระบบ').type='submit'
 form.onsubmit=e=>{e.preventDefault();run(async()=>{
  try{const result=await portalApi('login',input.value);if(typeof result?.token!=='string'||!result.token)throw Error('ไม่พบ Token');sessionStorage.setItem('portalToken',result.token);await refresh()}
  catch(err){sessionStorage.removeItem('portalToken');loginGate();throw err}finally{input.value=''}
 })}
}
async function boot(){
 if(!sessionStorage.getItem('portalToken')){loginGate();return}
 try{await refresh()}catch(e){sessionStorage.removeItem('portalToken');loginGate();throw e}
}
run(boot)
