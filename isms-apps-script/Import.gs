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
