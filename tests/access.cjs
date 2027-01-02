const vm=require('node:vm'),fs=require('node:fs'),assert=require('node:assert/strict')
const env={}
vm.runInNewContext(fs.readFileSync(__dirname+'/../backend/IsmsV4Guard.gs','utf8'),env)
const guard=env.requireIsmsV4Access_,check=env.checkIsmsV4Pose_
for(const role of ['admin','viewer','operator']){
 for(const action of ['list','file'])guard(role,{action})
 for(const action of ['delete','save']){
  for(const table of ['Equipment','Settings','Types','Categories']){
   const call=()=>guard(role,{action,table,role:'admin'})
   if(role==='admin')call()
   else assert.throws(call,/FORBIDDEN/)
  }
 }
}
assert.throws(()=>guard('',{action:'list'}),/AUTH/)
const status={action:'status',id:'a',table:'Equipment',data:{status:'ok'}}
guard('operator',status)
assert.throws(()=>guard('viewer',status),/FORBIDDEN/)
assert.throws(()=>guard('operator',{...status,data:{x:5}}),/FORBIDDEN/)
const pose={plan:'A',version:4,confirmed:true,mode:'underground',x:4,z:5,ground:.2,height:-1.3,depth:1,width:1,length:2,sizeY:1,lidX:0,lidZ:0,lidY:.2,yaw:0,tilt:0}
const test=(v,arr=[])=>check({action:'save',table:'Settings',data:{name:'equipment-3d:a',value:JSON.stringify({...pose,...v})}},[{id:'a'}],arr)
test({});test({mode:'floor',height:.7})
assert.throws(()=>test({height:1}),/HEIGHT/)
assert.throws(()=>test({mode:'surface'}),/SURFACE/)
assert.throws(()=>test({},[{id:'duplicate',name:'equipment-3d:a'}]),/CONFLICT/)
console.log('Access/pose policy unit tests passed (local only)')
