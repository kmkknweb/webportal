const assert=require('node:assert/strict')
const code=require('node:fs').readFileSync('staging/assetmgmt.patch','utf8').split('\n').filter(l=>l.startsWith('+')&&!l.startsWith('+++')).map(l=>l.slice(1)).join('\n')
async function test(search,rows,expected){
 const window={},location={search}
 let selected=null,warning=false,SELECTED_ASSET=null
 const alert=()=>warning=true,apiGet=async()=>({rows,total:rows.length}),openCreateModal=()=>{},selectCreateSearchAsset=i=>selected=window._createSearchRows[i].id
 await eval('(async()=>{'+code+'})()')
 assert.equal(selected,expected)
 assert.equal(warning,!expected)
}
const row={id:4,asset_tag:'A &1'}
;(async()=>{
 await test('?assetId=A%20%261',[row],4)
 await test('?assetId=A',[row],null)
 await test('?assetId=A%20%261',[row,row],null)
 await test('?assetId=A&assetId=B',[row],null)
 console.log('asset patch assertions passed')
})()
