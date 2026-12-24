const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict')
const sheets={},config={PORTAL:'https://script.google.com/macros/s/test/exec',IDENTITY:'subject',ROLES:'{"a":"admin","o":"operator"}'}
const book={getSheetByName:k=>sheets[k],insertSheet:k=>{
 const rows=[]
 return sheets[k]={appendRow:r=>rows.push(r),getLastRow:()=>rows.length,getDataRange:()=>({getValues:()=>rows}),getRange:i=>({setValues:([v])=>rows[i-1]=v})}
}}
const files={},folder=id=>({getId:()=>id,isTrashed:()=>false,getParents:()=>({next:()=>folder('root')}),createFolder:folder,createFile:b=>{
 const f=crypto.randomUUID()
 return files[f]={getId:()=>f,getParents:()=>({next:()=>folder(id)}),isTrashed:()=>false,getSize:()=>b.bytes.length,getMimeType:()=>b.mime,getBlob:()=>({getBytes:()=>b.bytes})}
}})
const app=vm.createContext({
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>config[k],setProperty:(k,v)=>config[k]=v})},
 LockService:{getScriptLock:()=>({tryLock:()=>!config.busy,releaseLock(){}})},
 SpreadsheetApp:{create:()=>({getId:()=>'book'}),openById:()=>book,flush(){}},
 DriveApp:{getFolderById:folder,createFolder:()=>folder('root'),getFileById:id=>files[id]},
 Utilities:{getUuid:()=>crypto.randomUUID(),base64Decode:s=>Buffer.from(s,'base64'),base64Encode:b=>b.toString('base64'),newBlob:(bytes,mime)=>({bytes,mime})},
 UrlFetchApp:{fetch:(_,o)=>({getContentText:()=>{const [subject]=JSON.parse(o.payload).args;return JSON.stringify({ok:['a','o','v'].includes(subject),result:{subject}})}})},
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
 fail({token:'bad'},'AUTH');fail({token:'v'},'DENIED');fail({id:'bad'},'REFERENCE')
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
