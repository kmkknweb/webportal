# ISMS staging · คัดลอกลง Apps Script

ใช้บัญชีเจ้าของโฟลเดอร์ ISMS staging สร้างโปรเจกต์ Apps Script ใหม่ชื่อ ISMS Staging เปิด Code.gs ลบเฉพาะ myFunction ที่มากับโปรเจกต์ใหม่ แล้วกดปุ่มคัดลอกมุมขวาบนของกรอบโค้ดทั้ง 6 ส่วน วางต่อกันตามลำดับในไฟล์เดียว เว้นบรรทัดระหว่างส่วน ห้ามวางทับโค้ด CCTV หรือระบบเดิม

เมื่อวางครบแล้วบันทึก เลือก **startISMS** แล้วกด Run ตรวจสิทธิ์ที่ Google ขอด้วยบัญชีเจ้าของ ฟังก์ชันนี้บันทึกการเชื่อมต่อใน Script Properties ของโปรเจกต์ใหม่และอ่านจำนวนจากฐานที่มีอยู่ ไม่เขียนลงชีต ไม่ต้องรัน setup หรือ copyCCTV และยังไม่ต้อง Deploy

ดู Execution log ค่าที่คาดไว้ ณ วันเตรียมข้อมูลคือ อุปกรณ์ 28 ไฟล์แนบ 28 หมวด 9 ประเภท 29 หากพบ MISSING ให้ตรวจบัญชีและตำแหน่งโฟลเดอร์ ถ้าพบ AMBIGUOUS, SHARING, SCHEMA หรือ CONFLICT ให้หยุดส่งเฉพาะข้อความผิดพลาด ห้ามเปลี่ยนการแชร์เพื่อให้ผ่าน

หากเคยติดตั้ง 5 ส่วนแล้ว สามารถเพิ่มเฉพาะส่วนที่ 6 เพื่อทดสอบแบบอ่านอย่างเดียวได้ ก่อน Deploy ต้องใช้ส่วนที่ 2 และ 3 รุ่นล่าสุดซึ่งป้องกันการบันทึกทับผังตรวจสอบ

## Part 1

โครงสร้างและการอ่านฐานข้อมูล

```javascript
const states=['ปกติ','ชำรุด','รอแก้ไข','อยู่ระหว่างซ่อม','ไม่ใช้งาน','ยังไม่ตรวจสอบ']
const schema={
 Equipment:'name type brand model quantity unit location building zone installed status notes assetId assetName area plan x y angle fields issue found resolution',
 Categories:'name icon disabled', Types:'name category icon disabled',
 FieldDefinitions:'name type kind unit choices required order disabled',
 Plans:'name file',Areas:'name plan points',
 EquipmentRelations:'source target kind',Attachments:'equipment file name',
 DocumentLinks:'source viewer name',Settings:'name value'
}
const seeds={
 CCTV:'กล้องภายใน|กล้องภายนอก|NVR/DVR|PoE switch',ไฟฟ้า:'MDB|DB|ตู้ควบคุม|breaker|meter',
 ไฟส่องสว่าง:'หลอด/โคม|เสาสปอร์ตไลท์|ไฟฉุกเฉิน',ไฟประดับ:'พื้นที่|วงจร|หลังคา',
 ประปา:'ถัง|ปั๊ม|วาล์ว|มิเตอร์|กรอง',ความปลอดภัย:'ถังดับเพลิง|smoke detector|alarm',
 'ปรับอากาศ/ระบายอากาศ':'แอร์|พัดลม',เสียง:'ลำโพง|amp|mic',อื่นๆ:'ทั่วไป'}
function check(v,m='INVALID'){if(!v)throw Error(m);return v}
function props(){return PropertiesService.getScriptProperties()}
function locked(fn){
 const lock=LockService.getScriptLock()
 check(lock.tryLock(10000),'BUSY')
 try{return fn()}finally{try{SpreadsheetApp.flush()}finally{lock.releaseLock()}}
}
function setup(){return locked(()=>{
 const p=props()
 if(!p.getProperty('BOOK'))p.setProperty('BOOK',SpreadsheetApp.create('ISMS staging').getId())
 if(!p.getProperty('ROOT'))p.setProperty('ROOT',DriveApp.createFolder('ISMS staging').getId())
 const root=DriveApp.getFolderById(p.getProperty('ROOT'))
 for(const k of ['Plans','Attachments'])if(!p.getProperty(k))p.setProperty(k,root.createFolder(k).getId())
 const book=SpreadsheetApp.openById(p.getProperty('BOOK'))
 for(const k of [...Object.keys(schema),'History']){
  const s=book.getSheetByName(k)||book.insertSheet(k)
  if(!s.getLastRow())s.appendRow(['id','json'])
 }
 const db=readDB()
 Object.entries(seeds).forEach(([name,list],i)=>{
  const category='cat'+i
  seed('Categories',category,{name})
  list.split('|').forEach((name,j)=>seed('Types',category+'t'+j,{name,category}))
 })
 function seed(k,id,data){if(!db[k].some(x=>x.id===id))persist(db,k,null,{...data,id},'setup')}
})}
function sheet(k){return SpreadsheetApp.openById(props().getProperty('BOOK')).getSheetByName(k)}
function readDB(){
 const db={}
 for(const k of [...Object.keys(schema),'History'])db[k]=sheet(k).getDataRange().getValues().slice(1).map(r=>JSON.parse(r[1]))
 return db
}
function persist(db,k,old,row,actor){
 const time=new Date().toISOString()
 Object.assign(row,{actor,time,rev:(old?.rev||0)+1})
 const event={table:k,old,row,time,actor}
 const json=JSON.stringify(event)
 check(json.length<48000)
 // Write ahead, reconcile incomplete entries against revision after a service failure.
 sheet('History').appendRow([Utilities.getUuid(),json])
 SpreadsheetApp.flush()
 const index=old?db[k].indexOf(old):db[k].length
 sheet(k).getRange(index+2,1,1,2).setValues([[row.id,JSON.stringify(row)]])
 db[k][index]=row
}
function find(db,k,id){return check(db[k].find(r=>r.id===id&&!r.deleted),'REFERENCE')}
function unit(n){return Number.isFinite(n)&&n>=0&&n<=1}
function validDate(s){return /^\d{4}-\d\d-\d\d$/.test(s)&&!isNaN(Date.parse(s))&&new Date(s).toISOString().startsWith(s)}
```

## Part 2

ตรวจข้อมูลและสิทธิ์การแก้ไข

```javascript
function validate(db,k,r,old){
 if('name' in r||schema[k].includes('name'))check(r.name?.trim())
 for(const [key,v] of Object.entries(r)){
  if((key==='x'||key==='y')&&v===null)continue
  if(['points','fields','file','legacy','rev','deleted','imported','snapshot'].includes(key))continue
  if(['disabled','required'].includes(key))check(typeof v==='boolean')
  else if(['x','y'].includes(key))check(unit(v))
  else check(typeof v==='string'&&v.length<=4000)
 }
 if(k==='Types'){
  const c=find(db,'Categories',r.category)
  check(!c.disabled||old?.category===c.id)
 }
 if(k==='FieldDefinitions'){
  find(db,'Types',r.type)
  check(['text','number','date','boolean','select'].includes(r.kind))
  if(r.kind==='select')check(r.choices?.trim())
  if(old)check(old.type===r.type&&old.kind===r.kind)
 }
 if(k==='Equipment'){
  const t=find(db,'Types',r.type),cat=find(db,'Categories',t.category)
  check(old?.type===r.type||!t.disabled&&!cat.disabled)
  check(states.includes(r.status)&&(!r.quantity||Number(r.quantity)>0))
  for(const d of [r.installed,r.found])if(d)check(validDate(d))
  if(r.angle!=null&&r.angle!=='')check(+r.angle>=0&&+r.angle<=360)
  if(r.area){const a=find(db,'Areas',r.area);check(!r.plan||a.plan===r.plan)}
  if(r.plan){check(!find(db,'Plans',r.plan).review,'REVIEW_ONLY');check(unit(r.x)&&unit(r.y))}
  else check(r.x==null&&r.y==null)
  check(!r.fields||typeof r.fields==='object'&&!Array.isArray(r.fields))
  const fields={...old?.fields}
  for(const [id,v] of Object.entries(r.fields||{})){
   const f=find(db,'FieldDefinitions',id)
   if(old?.fields?.[id]===v)continue
   check(f.type===r.type&&!f.disabled&&typeof v==='string'&&v.length<=2000)
   if(v)check(({text:true,number:Number.isFinite(+v),date:validDate(v),boolean:['true','false'].includes(v),select:f.choices?.split('|').includes(v)})[f.kind])
   fields[id]=v
  }
  for(const f of db.FieldDefinitions)if(!f.deleted&&!f.disabled&&f.type===r.type&&f.required)check(fields[f.id],'REQUIRED')
  r.fields=fields
 }
 if(k==='Areas'){
  check(!find(db,'Plans',r.plan).review,'REVIEW_ONLY')
  check(!old||old.plan===r.plan)
  check(Array.isArray(r.points)&&r.points.length>=3&&r.points.every(p=>Array.isArray(p)&&p.length===2&&p.every(unit)))
 }
 if(k==='EquipmentRelations'){
  find(db,'Equipment',r.source)
  check(['controls','power','water','connects','part-of','serves'].includes(r.kind)&&r.source!==r.target)
  find(db,r.kind==='serves'?'Areas':'Equipment',r.target)
  check(!db[k].some(x=>!x.deleted&&x!==old&&x.source===r.source&&x.target===r.target&&x.kind===r.kind),'DUPLICATE')
 }
 if(k==='DocumentLinks'){
  check(['construcplan.html','electricity.html','water.html'].includes(r.viewer))
  check([...db.Equipment,...db.Areas].some(x=>!x.deleted&&x.id===r.source))
 }
 if(k==='Attachments')find(db,'Equipment',r.equipment)
}
function mutate(db,q,user){
 const {table:k,action,id,data={}}=q
 check(Object.hasOwnProperty.call(schema,k))
 check(user.role==='admin'||(action==='status'&&k==='Equipment'&&user.role==='operator'),'DENIED')
 const old=id?find(db,k,id):null
 check(!old?.review,'REVIEW_ONLY')
 check(old?old.rev===q.rev:action==='save','CONFLICT')
 const row={...old,id:old?.id||Utilities.getUuid()}
 if(action==='delete'){
  for(const list of Object.keys(schema))for(const x of db[list])if(!x.deleted)
   check(!Object.keys(x.fields||{}).includes(id)&&!['type','category','source','target','area','plan','equipment'].some(a=>x[a]===id),'IN_USE')
  row.deleted=true
 }else{
  check(action==='save'||action==='status'&&k==='Equipment')
  const keys=(action==='status'?'status issue found resolution':schema[k]).split(' ')
  for(const [key,value] of Object.entries(data)){
   check(keys.includes(key)&&key!=='file')
   row[key]=value
  }
  if(action==='status')check(states.includes(data.status))
  else validate(db,k,row,old)
  if(['Plans','Attachments'].includes(k)&&!old)row.file=upload(k,q.upload)
 }
 persist(db,k,old,row,user.actor)
 return row.id
}
```

## Part 3

ตรวจไฟล์และรับคำขอ API

```javascript
function folder(k){
 const p=props(),f=DriveApp.getFolderById(p.getProperty(k))
 check(!f.isTrashed()&&f.getParents().next().getId()===p.getProperty('ROOT'))
 return f
}
function detectedMime(b,declared){
 // Historical Drive uploads may have PNG/JPEG metadata but WebP bytes.
 if(!['image/png','image/jpeg','image/webp'].includes(declared))return declared
 const tag=i=>String.fromCharCode(...b.slice(i,i+4))
 if(b.length>=30&&tag(0)==='RIFF'&&tag(8)==='WEBP'&&['VP8 ','VP8L','VP8X'].includes(tag(12))){
  const size=[4,5,6,7].reduce((n,i)=>n+(b[i]&255)*256**(i-4),0)
  check(size===b.length-8)
  return 'image/webp'
 }
 return declared
}
function verify(k,m,b){
 check(b.length>0&&b.length<=4000000)
 const h=b.slice(0,8).map(x=>x&255).join(',')
 check(m==='image/webp'&&detectedMime(b,'image/png')==='image/webp'||m==='image/png'&&h.startsWith('137,80,78,71,13,10,26,10')||m==='image/jpeg'&&h.startsWith('255,216,255,')||k==='Attachments'&&m==='application/pdf'&&h.startsWith('37,80,68,70,45,'))
}
function upload(k,u){
 check(u?.body?.length<5400000)
 const bytes=Utilities.base64Decode(u.body)
 verify(k,u.mime,bytes)
 return folder(k).createFile(Utilities.newBlob(bytes,u.mime,Utilities.getUuid())).getId()
}
function dispatch(q){
 const p=props(),url=p.getProperty('PORTAL')
 check(typeof q.token==='string'&&q.token&&/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(url),'AUTH')
 const a=JSON.parse(UrlFetchApp.fetch(url,{method:'post',contentType:'text/plain',payload:JSON.stringify({action:'getSettings',args:[q.token]})}).getContentText())
 check(a.ok===true&&a.result&&typeof a.result==='object','AUTH')
 const actor=a.result[p.getProperty('IDENTITY')||''],roles=JSON.parse(p.getProperty('ROLES')||'{}')
 const role=typeof actor==='string'&&actor&&Object.prototype.hasOwnProperty.call(roles,actor)?roles[actor]:'viewer'
 check(['admin','operator','viewer'].includes(role),'DENIED')
 if(p.getProperty('RESTRICTED')!=='false'){
  check(typeof actor==='string'&&actor&&Object.prototype.hasOwnProperty.call(roles,actor),'DENIED')
 }
 const user={actor:role==='viewer'?'viewer':actor,role}
 return locked(()=>{
  const db=readDB(),k=q.table
  if(q.action==='list'){
   for(const name of Object.keys(schema))db[name]=db[name].filter(x=>!x.deleted)
   return JSON.parse(JSON.stringify({...db,role},(key,v)=>['file','legacy'].includes(key)?undefined:v))
  }
  if(q.action==='file'){
   check(['Plans','Attachments'].includes(k))
   const record=find(db,k,q.id)
   const origin=k==='Attachments'&&record.imported&&record.snapshot?'Snapshot':k
   const f=DriveApp.getFileById(record.file)
   check(!f.isTrashed()&&f.getParents().next().getId()===folder(origin).getId()&&f.getSize()<=4000000)
   const b=f.getBlob().getBytes(),mime=detectedMime(b,f.getMimeType())
   verify(k,mime,b)
   return 'data:'+mime+';base64,'+Utilities.base64Encode(b)
  }
  return mutate(db,q,user)
 })
}
function doPost(e){
 let response
 try{response={ok:true,result:dispatch(JSON.parse(e.postData.contents))}}
 catch(err){response={ok:false,error:/^(AUTH|DENIED|INVALID|REVIEW_ONLY|BUSY|CONFLICT|REFERENCE|IN_USE|DUPLICATE|REQUIRED)$/.test(err.message)?err.message:'SERVICE'}}
 return ContentService.createTextOutput(JSON.stringify(response)).setMimeType(ContentService.MimeType.JSON)
}
```

## Part 4

เชื่อมฐานส่วนตัวและตรวจจำนวน

```javascript
// Editor-only bootstrap for the already provisioned private staging folder.
function bindStaging(){
 return locked(()=>{
  const p=props()
  function one(it){
   check(it.hasNext(),'MISSING')
   const v=it.next()
   check(!it.hasNext()&&!v.isTrashed(),'AMBIGUOUS')
   check(v.getSharingAccess()===DriveApp.Access.PRIVATE&&!v.getEditors().length&&!v.getViewers().length,'SHARING')
   return v
  }
  const root=one(DriveApp.getRootFolder().getFoldersByName('ISMS staging'))
  const book=one(root.getFilesByName('ISMS staging DB'))
  const ss=SpreadsheetApp.openById(book.getId())
  for(const k of [...Object.keys(schema),'History']){
   const s=ss.getSheetByName(k)
   check(s&&s.getRange(1,1,1,2).getDisplayValues()[0].join(',')==='id,json','SCHEMA')
  }
  const ids={BOOK:book.getId(),ROOT:root.getId(),RESTRICTED:'true'}
  for(const k of ['Plans','Attachments','Snapshot'])ids[k]=one(root.getFoldersByName(k)).getId()
  for(const [k,v] of Object.entries(ids))check(!p.getProperty(k)||p.getProperty(k)===v,'CONFLICT')
  p.setProperties(ids,false)
  return 'Bound staging only'
 })
}

function startISMS() {
  bindStaging()
  const db = readDB()
  const count = key => db[key].filter(row => !row.deleted).length
  console.log('ISMS staging | อุปกรณ์ ' + count('Equipment') +
    ' | ไฟล์แนบ ' + count('Attachments') +
    ' | หมวด ' + count('Categories') +
    ' | ประเภท ' + count('Types'))
}
```

## Part 5

เครื่องมือนำเข้ากล้องสำหรับภายหลัง วางไว้โดยยังไม่ต้องรัน

```javascript
// Editor only. Never route these functions from doPost.
function inspectCCTV(){return importCCTV_(false)}
function copyCCTV(){return importCCTV_(true)}
function importCCTV_(write){
 return locked(()=>{
  const p=props(),source=p.getProperty('CCTV_SOURCE')
  check(source&&source!==p.getProperty('BOOK'))
  const src=SpreadsheetApp.openById(source)
  function rows(k,header){
   const [keys,...list]=src.getSheetByName(k).getDataRange().getDisplayValues()
   check(keys.join(' ')===header,'SCHEMA')
   return list.map(v=>Object.fromEntries(keys.map((key,i)=>[key,v[i]||''])))
  }
  const cameras=rows('Cameras','id name zone location model resolution status x y angle imageId notes updatedAt deleted')
  const history=rows('History','timestamp action cameraId before after')
  check(new Set(cameras.map(c=>c.id)).size===cameras.length,'DUPLICATE')
  const db=readDB(),report=[]
  for(const c of cameras){
   const id=c.id,old=db.Equipment.find(x=>x.id===id)
   const state={'ใช้งานได้':states[0],'ใช้งานไม่ได้':states[1]}[c.status]
   const date=c.notes.match(/ติดตั้ง:\s*(\d{4}-\d\d-\d\d)/)?.[1]
   const errors=[]
   if(!/^[A-Za-z0-9_-]+$/.test(id)||!['indoor','outdoor'].includes(c.zone)||!c.name.trim())errors.push('identity')
   if(!state||c.deleted&&c.deleted.toLowerCase()!=='false')errors.push('state')
   if(!date||!validDate(date))errors.push('date')
   if(!c.x||!c.y||!unit(c.x/100)||!unit(c.y/100))errors.push('coordinates')
   const plan=p.getProperty('VERIFIED_'+c.zone)
   if(!db.Plans.some(r=>!r.deleted&&r.id===plan))errors.push('plan')
   const legacy={camera:c,events:history.filter(h=>h.cameraId===id)}
   if(old&&JSON.stringify(old.legacy)===JSON.stringify(legacy)&&!old.plan&&old.rev===1&&!old.deleted&&db.Attachments.some(a=>a.equipment===id&&a.imported&&!a.deleted)){
    const result=errors.length?'awaiting verification':write?'placed':'ready to place'
    if(!errors.length&&write){
     const placed={...old,plan,x:c.x/100,y:c.y/100}
     validate(db,'Equipment',placed,old)
     persist(db,'Equipment',old,placed,'migration')
    }
    report.push({id,result,errors})
    continue
   }
   if(old&&(JSON.stringify(old.legacy)!==JSON.stringify(legacy)||db.Attachments.some(a=>a.equipment===id&&a.imported))){
    report.push({id,result:JSON.stringify(old.legacy)===JSON.stringify(legacy)?'already copied':'review difference',errors})
    continue
   }
   let bytes,mime
   try{
    const file=DriveApp.getFileById(c.imageId)
    check(!file.isTrashed()&&file.getSize()<=4000000&&file.getParents().next().getId()===p.getProperty('IMAGE_'+c.zone))
    bytes=file.getBlob().getBytes();mime=detectedMime(bytes,file.getMimeType());verify('Plans',mime,bytes)
   }catch(e){errors.push('image')}
   const r={id,name:c.name,type:c.zone==='indoor'?'cat0t0':'cat0t1',model:c.model,zone:c.zone,location:c.location,
    status:state,installed:date,notes:c.notes,angle:c.angle,plan,x:c.x/100,y:c.y/100,legacy,cameraResolution:c.resolution}
   if(!errors.length){
    try{validate(db,'Equipment',r);check(JSON.stringify(r).length<19000)}catch(e){errors.push('validation')}
   }
   report.push({id,result:errors.length?'blocked':'ready',errors,angleKnown:!!c.angle})
   if(write&&!errors.length){
    if(!old)persist(db,'Equipment',null,r,'migration')
    const file=upload('Attachments',{mime,body:Utilities.base64Encode(bytes)})
    persist(db,'Attachments',null,{id:Utilities.getUuid(),equipment:id,imported:true,file,name:'ภาพกล้อง '+id},'migration')
    report[report.length-1].result='copied'
   }
  }
  const summary={count:cameras.length,events:history.length,unmatched:history.filter(h=>!cameras.some(c=>c.id===h.cameraId)).length,report}
  console.log(JSON.stringify(summary))
  return summary
 })
}
```

## Part 6

ตรวจภาพและพิกัดแบบอ่านอย่างเดียว เพิ่มในไฟล์ Check.gs ของ ISMS Staging ได้ถ้าเคยวางส่วนที่ 1–5 แล้ว เลือก checkISMSFiles แล้วกด Run ใช้กับชุดทดสอบปัจจุบัน 28 ภาพ 2 ผัง 28 จุด ไม่ส่งรหัสผ่านหรือ token และไม่แก้ข้อมูล

```javascript
// Run from the editor only. No writes, credentials or file identifiers in the log.
function checkISMSFiles() {
  const db = readDB()
  const rows = k => db[k].filter(r => !r.deleted)
  const ids = new Set(rows('Equipment').map(r => r.id))
  const report = {photos:0, plans:0, points:0, failures:0}
  const linked = new Set(), pins = new Set()
  for (const k of ['Attachments','Plans']) {
    for (const r of rows(k)) {
      if (k === 'Attachments' ? !r.snapshot : !r.review) continue
      try {
        const parent = folder(k === 'Plans' ? 'Plans' : 'Snapshot')
        const f = DriveApp.getFileById(r.file)
        check(!f.isTrashed() && f.getParents().next().getId() === parent.getId())
        check(f.getSize() > 0 && f.getSize() <= 4000000)
        const b = f.getBlob().getBytes()
        verify('Plans', detectedMime(b, f.getMimeType()), b)
        if (k === 'Attachments') {
          check(ids.has(r.equipment) && !linked.has(r.equipment))
          linked.add(r.equipment)
          report.photos++
        } else {
          const points = JSON.parse(r.review)
          check(points.length === 14)
          for (const [id,x,y] of points) {
            const camera = find(db,'Equipment',id).legacy.camera
            check(!pins.has(id) && r.id === 'review-' + camera.zone)
            check(unit(x) && unit(y) && x === camera.x/100 && y === camera.y/100)
            pins.add(id)
          }
          report.points += points.length
          report.plans++
        }
      } catch (error) { report.failures++ }
    }
  }
  console.log(JSON.stringify(report))
  check(report.photos === 28 && report.plans === 2 && report.points === 28 &&
    !report.failures && [...pins].every(id => linked.has(id)), 'CHECK_FAILED')
}
```
