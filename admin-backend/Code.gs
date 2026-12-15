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
// Public deployment intentionally disabled until authorization and storage are configured.
function doGet(){return ContentService.createTextOutput(JSON.stringify({ok:false,message:'Portal Admin is not configured'})).setMimeType(ContentService.MimeType.JSON);}
