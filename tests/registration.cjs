const fs=require('node:fs'),assert=require('node:assert/strict'),vm=require('node:vm')
const context={E:'Equipment',db:{Settings:[]},get:()=>({category:'water',name:'ถัง'}),equipmentSymbol:()=>null,
 isCamera:()=>false,validPin:r=>Number.isFinite(r.x),symbolMap:new Map(),pinColor:()=>''}
vm.runInNewContext(fs.readFileSync(__dirname+'/../isms-v4.js','utf8'),context)
const {marker3d,estimate,autoSymbol,defaultMode}=context
const plan='clean-site-plan-01',r={id:'abc',x:525/1536,y:615/1536,plan}
assert.equal(estimate(r).x,14.5)
assert.equal(estimate(r).z,30.096)
assert.equal(estimate({...r,y:1034/1536}).z,64.1)
assert.equal(marker3d(r,0).p.mode,'floor')
assert.equal(marker3d({id:'xyz'},1).p.x,undefined)
for(const [name,mode] of [['ถังบำบัดน้ำเสีย','underground'],['ถังดักไขมัน','underground'],['บ่อพักน้ำเสีย','underground'],['ปั๊มน้ำเสีย','floor'],['เครื่องเติมอากาศ','floor'],['ท่อระบายน้ำเสีย','underground'],['วาล์ว','free'],['ตู้ควบคุมระบบบำบัด','surface']])
 assert.equal(defaultMode(autoSymbol({name})),mode)
const saved={name:'equipment-3d:abc',value:'invalid'}
context.db.Settings.push(saved)
assert(marker3d(r,0).blocked)
for(const style of [{manual:true},{normal:[1,0,0]}]){
 saved.value=JSON.stringify({plan,x:5,z:42,height:3,yaw:240,tilt:45,...style})
 const a=marker3d(r,0)
 assert(a.p.confirmed&&!a.blocked)
 assert.equal(a.p.x,5);assert.equal(a.p.yaw,240)
}
console.log('OK: calibrated anchors, type defaults, independent coordinates, legacy and corrupt settings')
