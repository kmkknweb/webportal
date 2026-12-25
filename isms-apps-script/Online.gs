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
function setup(){return bindStaging()}
function startISMS(){
 bindStaging()
 const db=readDB()
 return Object.fromEntries(Object.entries(db).map(([k,v])=>[k,v.length]))
}
function doGet(){
 return ContentService.createTextOutput(JSON.stringify({ok:true,service:'ISMS staging',version:'2.0',authenticationRequired:true})).setMimeType(ContentService.MimeType.JSON)
}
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
 check(Object.prototype.hasOwnProperty.call(schema,k))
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
  validate(db,k,row,old)
  if(['Plans','Attachments'].includes(k)&&!old)row.file=upload(k,q.upload)
 }
 persist(db,k,old,row,user.actor)
 return row.id
}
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
 {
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

