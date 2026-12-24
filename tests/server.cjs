const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict')
const sheets={},config={PORTAL:'https://script.google.com/macros/s/test/exec',IDENTITY:'subject',ROLES:'{"a":"admin","o":"operator","v":"viewer"}'}
const book={getSheetByName:k=>sheets[k],insertSheet:k=>{
 const rows=[]
 return sheets[k]={appendRow:r=>rows.push(r),getLastRow:()=>rows.length,getDataRange:()=>({getValues:()=>rows}),getRange:i=>({setValues:([v])=>rows[i-1]=v})}
}}
const files={},folder=id=>({getId:()=>id,isTrashed:()=>false,getParents:()=>({next:()=>folder('root')}),createFolder:folder,createFile:b=>{
 const f=crypto.randomUUID()
 return files[f]={getId:()=>f,getParents:()=>({next:()=>folder(id)}),isTrashed:()=>false,getSize:()=>b.bytes.length,getMimeType:()=>b.mime,getBlob:()=>({getBytes:()=>b.bytes})}
}})
const app=vm.createContext({console,
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>config[k],setProperty:(k,v)=>config[k]=v})},
 LockService:{getScriptLock:()=>({tryLock:()=>!config.busy,releaseLock(){}})},
 SpreadsheetApp:{create:()=>({getId:()=>'book'}),openById:()=>book,flush(){}},
 DriveApp:{getFolderById:folder,createFolder:()=>folder('root'),getFileById:id=>files[id]},
 Utilities:{getUuid:()=>crypto.randomUUID(),base64Decode:s=>Buffer.from(s,'base64'),base64Encode:b=>b.toString('base64'),newBlob:(bytes,mime)=>({bytes,mime})},
 UrlFetchApp:{fetch:(_,o)=>({getContentText:()=>{const [subject]=JSON.parse(o.payload).args;return JSON.stringify({ok:['a','o','v','unlisted'].includes(subject),result:{subject}})}})},
 ContentService:{MimeType:{},createTextOutput:s=>({setMimeType:()=>s})}
})
vm.runInContext(fs.readFileSync('isms-apps-script/Server.gs','utf8'),app)
app.setup();app.setup()
const call=q=>JSON.parse(app.doPost({postData:{contents:JSON.stringify(q)}}))
if(require.main===module){
 const list=()=>call({token:'a',action:'list'}).result
 assert.equal(list().Categories.length,9)
 const q={token:'a',action:'save',table:'Equipment',data:{name:'test',type:'cat0t0',status:'ปกติ'}}
 const fail=(args,msg)=>assert.equal(call({...q,...args}).error,msg)
 fail({token:'bad'},'AUTH');fail({token:'unlisted',action:'list'},'DENIED');fail({token:'v'},'DENIED');fail({id:'bad'},'REFERENCE')
 config.busy=true;fail({},'BUSY');config.busy=false
 Object.assign(q,{id:call(q).result,rev:1})
 assert.ok(q.id)
 fail({action:'status',token:'o',data:{name:'x'}},'INVALID')
 assert.ok(call({...q,action:'status',token:'o',data:{status:'ชำรุด'}}).ok)
 fail({},'CONFLICT')
 assert.equal(list().Equipment[0].status,'ชำรุด')
 fail({table:'Types',id:'cat0t0',action:'delete'},'IN_USE')
 fail({table:'Plans',id:null,upload:{mime:'image/png',body:'AAAA'},data:{name:'test'}},'INVALID')
 assert.ok(call({...q,rev:2,action:'delete'}).ok)
 assert.equal(list().Equipment.length,0)
 console.log('server assertions passed')
}
module.exports=call
if(require.main===module){
 vm.runInContext(fs.readFileSync('isms-apps-script/Import.gs','utf8'),app)
 const upload={body:'iVBORw0KGgo=',mime:'image/png'}
 config.VERIFIED_indoor=call({token:'a',action:'save',table:'Plans',data:{name:'test'},upload}).result
 config.IMAGE_indoor='Plans';config.CCTV_SOURCE='source'
 const camera=['CAM-01','test','indoor','','','','ใช้งานได้','55','25','',Object.keys(files)[0],'ติดตั้ง: 2024-02-29','','FALSE']
 const source={Cameras:['id name zone location model resolution status x y angle imageId notes updatedAt deleted'.split(' '),camera],History:['timestamp action cameraId before after'.split(' ')]}
 app.SpreadsheetApp.openById=id=>id==='source'?{getSheetByName:k=>({getDataRange:()=>({getDisplayValues:()=>source[k]})})}:book
 assert.equal(app.inspectCCTV().report[0].result,'ready')
 assert.equal(app.copyCCTV().report[0].result,'copied')
 assert.equal(app.copyCCTV().report[0].result,'already copied')
 const db=call({token:'v',action:'list'}).result
 assert.equal(db.Attachments.length,1)
 assert.equal(db.Equipment[0].x,.55)
 assert.equal(db.Equipment[0].legacy,undefined)
 console.log('migration assertions passed')
}

if(require.main===module){
 const header=Buffer.alloc(30)
 header.write('RIFF');header.writeUInt32LE(22,4);header.write('WEBPVP8X',8)
 assert.equal(app.detectedMime(header,'image/png'),'image/webp')
 assert.throws(()=>app.verify('Plans','image/webp',Buffer.from('bad')))
 header.writeUInt32LE(123,4)
 assert.throws(()=>app.detectedMime(header,'image/jpeg'))
 console.log('file signature assertions passed')
}
if(require.main===module){
 const list=()=>call({token:'a',action:'list'}).result
 const a=list().Attachments[0]
 const q={action:'file',table:'Attachments',id:a.id,token:'v'}
 const cell=sheets.Attachments.getDataRange().getValues()[1]
 cell[1]=JSON.stringify({...JSON.parse(cell[1]),snapshot:true})
 config.Snapshot='wrong'
 assert.equal(call(q).ok,false)
 config.Snapshot='Attachments'
 assert.ok(call(q).result.startsWith('data:image/png'))
 const row=sheets.Equipment.getDataRange().getValues().find(r=>r[0]==='CAM-01')
 const unplaced=JSON.parse(row[1])
 for(const k of ['plan','x','y'])delete unplaced[k]
 row[1]=JSON.stringify(unplaced)
 assert.equal(app.inspectCCTV().report[0].result,'ready to place')
 assert.equal(app.copyCCTV().report[0].result,'placed')
 assert.equal(app.copyCCTV().report[0].result,'already copied')
 assert.equal(list().Attachments.length,1)
 console.log('snapshot folder and placement checks passed')
}
if(require.main===module){
 const cell=sheets.Plans.getDataRange().getValues()[1]
 const plan=JSON.parse(cell[1])
 cell[1]=JSON.stringify({...plan,review:'[]'})
 const q={token:'a',table:'Plans',id:plan.id,rev:1,action:'delete'}
 assert.equal(call(q).error,'REVIEW_ONLY')
 assert.equal(call({...q,action:'save',data:{name:'new'}}).error,'REVIEW_ONLY')
 assert.equal(call({token:'a',table:'Equipment',action:'save',data:{name:'new',type:'cat0t0',status:'ปกติ',plan:plan.id,x:.4,y:.5}}).error,'REVIEW_ONLY')
 vm.runInContext(fs.readFileSync('isms-apps-script/Check.gs','utf8'),app)
 assert.throws(()=>app.checkISMSFiles(),/CHECK_FAILED/)
 console.log('review guard and incomplete snapshot checks passed')
}
