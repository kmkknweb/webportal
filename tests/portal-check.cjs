const vm=require('node:vm'),fs=require('node:fs'),assert=require('node:assert/strict')
let report
const context=vm.createContext({document:{
 createElement:()=>({append:(title,result)=>{report=result.textContent}}),
 body:{replaceChildren(){}}
}})
vm.runInContext(fs.readFileSync('staging/portal-check.js','utf8'),context)
context.showISMSCheck({hours:1,folders:[],token:'hidden'})
assert.match(report,/ไม่พบช่อง/)
context.showISMSCheck({email:'private@example.invalid',role:'admin',password:'secret',user:{id:'hidden'}})
assert.match(report,/email · มีข้อความ/)
assert.doesNotMatch(report,/private|secret|hidden|admin/)
console.log('redacted portal checks passed')
const build=require('../staging/build-portal.cjs')
const original="<script>async function start(){settings=await api('getSettings',token);throw Error('should return')}</script>"
const check=build(original,fs.readFileSync('staging/portal-check.js','utf8'))
assert.throws(()=>build('<script></script>',''))
const test=vm.createContext({URLSearchParams,location:{search:'?next=isms-check'},token:'test',document:context.document,
 api:async(action,t)=>{assert.equal(action,'getSettings');assert.equal(t,'test');return {role:'hidden'}}})
vm.runInContext(check.slice(8,-9),test)
test.start().then(()=>{assert.match(report,/role · มีข้อความ/);assert.doesNotMatch(report,/hidden/);console.log('staging route passed')})
