// Portal Admin V2: initial configuration and validation.
const PORTAL_GROUPS = {
 boardmeeting:'ประชุมกรรมการ', honormeeting:'ประชุมกิตติมศักดิ์', workpartymeeting:'ประชุมคณะทำงาน',
 'Electric.mainbuilding':'ไฟฟ้า อาคารหลัก','Electric.mainpavi':'ไฟฟ้า ศาลาหลัก','Electric.Outdoor':'ไฟฟ้า ภายนอก','Electric.pavi1':'ไฟฟ้า ศาลา 1','Electric.pavi2':'ไฟฟ้า ศาลา 2','Electric.storage':'ไฟฟ้า ห้องเก็บของ','Electric.architecturelighting':'ไฟสถาปัตยกรรม',
 'Watersupply.water':'ประปา','Watersupply.drainage':'ระบายน้ำ','Watersupply.wastewater':'น้ำเสีย','Watersupply.septic':'บ่อเกรอะ',
 'Constructplan.indoor':'ก่อสร้าง ภายใน','Constructplan.outdoor':'ก่อสร้าง ภายนอก','Constructplan.master':'ผังแม่บท','lawdoc.main':'กฎหมาย','finance.main':'การเงิน'
};
// Run manually in Apps Script editor. No public endpoint exposes folder IDs.
function validatePortalFolders() {
 const props=PropertiesService.getScriptProperties();
 const result=Object.keys(PORTAL_GROUPS).map(key=>{
   const id=props.getProperty('FOLDER_'+key);
   if(!id)return {key,label:PORTAL_GROUPS[key],status:'missing'};
   try {const folder=DriveApp.getFolderById(id);return {key,label:PORTAL_GROUPS[key],status:'ok',name:folder.getName()};}
   catch(e){return {key,label:PORTAL_GROUPS[key],status:'inaccessible'};}
 });
 console.log(JSON.stringify(result,null,2));
 return result;
}

function doGet(){return HtmlService.createHtmlOutputFromFile('Admin').setTitle('Web Portal Admin');}
function authorize_(){const email=Session.getActiveUser().getEmail();const allowed=(PropertiesService.getScriptProperties().getProperty('ADMIN_EMAILS')||'').split(',').map(x=>x.trim().toLowerCase());if(!email||!allowed.includes(email.toLowerCase()))throw new Error('ไม่มีสิทธิ์');}
function folder_(key){authorize_();if(!Object.prototype.hasOwnProperty.call(PORTAL_GROUPS,key))throw new Error('Invalid category');const id=PropertiesService.getScriptProperties().getProperty('FOLDER_'+key);if(!id)throw new Error('ยังไม่ได้ตั้งค่าโฟลเดอร์');return DriveApp.getFolderById(id);}
function categories(){authorize_();return PORTAL_GROUPS;}
function listDocuments(key){const it=folder_(key).getFiles(),out=[];while(it.hasNext()&&out.length<500){const f=it.next();out.push({id:f.getId(),name:f.getName(),url:f.getUrl()});}return out;}
function uploadDocument(key,name,mime,data){const folder=folder_(key);if(!name||name.length>200||typeof data!=='string'||data.length>14000000)throw new Error('ไฟล์ไม่ถูกต้องหรือเกิน 10 MB');const bytes=Utilities.base64Decode(data);if(bytes.length>10000000)throw new Error('ไฟล์ใหญ่เกินกำหนด');const f=folder.createFile(Utilities.newBlob(bytes,mime||'application/octet-stream',name));return {name:f.getName(),url:f.getUrl()};}
function renameDocument(key,id,name){const folder=folder_(key);if(!name||name.length>200)throw new Error('ชื่อไม่ถูกต้อง');const f=DriveApp.getFileById(id),p=f.getParents();let ok=false;while(p.hasNext())if(p.next().getId()===folder.getId())ok=true;if(!ok)throw new Error('ไฟล์ไม่อยู่ในหมวดนี้');f.setName(name);return true;}
