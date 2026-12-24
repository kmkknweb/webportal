// Build only the diagnostic copy into a new directory outside the checkout.
const fs=require('node:fs'),path=require('node:path'),os=require('node:os')
function build(html,probe){
 const start="async function start(){settings=await api('getSettings',token);"
 if(html.split(start).length!==2||html.split('<script>').length!==2) throw Error('Unexpected portal version')
 return html.replace('<script>',()=>'<script>\n'+probe+'\n')
   .replace(start,start+"if(new URLSearchParams(location.search).get('next')==='isms-check'){showISMSCheck(settings);return;}")
}
if(require.main===module){
 const page=build(fs.readFileSync(path.join(__dirname,'../admin.html'),'utf8'),
   fs.readFileSync(path.join(__dirname,'portal-check.js'),'utf8'))
 const dir=fs.mkdtempSync(path.join(os.tmpdir(),'isms-check-'))
 fs.writeFileSync(path.join(dir,'admin.html'),page,{flag:'wx',mode:0o600})
 console.log(dir)
}
module.exports=build
