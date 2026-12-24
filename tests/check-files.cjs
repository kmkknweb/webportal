const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict')
const db={Equipment:[],Attachments:[],Plans:[]}
for(const zone of ['indoor','outdoor']){
 const points=[]
 for(let i=0;i<14;i++){
  const id=zone+i
  db.Equipment.push({id,legacy:{camera:{zone,x:'25',y:'50'}}})
  db.Attachments.push({snapshot:true,equipment:id,file:'Snapshot'})
  points.push([id,.25,.5])
 }
 db.Plans.push({id:'review-'+zone,review:JSON.stringify(points),file:'Plans'})
}
const bytes=Buffer.alloc(30)
bytes.write('RIFF');bytes.writeUInt32LE(22,4);bytes.write('WEBPVP8X',8)
let report
const app=vm.createContext({console:{log:s=>report=JSON.parse(s)},DriveApp:{getFileById:id=>({
 isTrashed:()=>false,getParents:()=>({next:()=>({getId:()=>id})}),getSize:()=>bytes.length,
 getBlob:()=>({getBytes:()=>bytes}),getMimeType:()=>'image/jpeg'
})}})
for(const file of ['Server','Check'])vm.runInContext(fs.readFileSync('isms-apps-script/'+file+'.gs','utf8'),app)
app.folder=id=>({getId:()=>id})
app.readDB=()=>db
app.checkISMSFiles()
assert.deepEqual(report,{photos:28,plans:2,points:28,failures:0})
db.Equipment[0].legacy.camera.x='29'
assert.throws(()=>app.checkISMSFiles(),/CHECK_FAILED/)
assert.equal(report.failures,1)
console.log('28-file mock and mismatched coordinate passed')
