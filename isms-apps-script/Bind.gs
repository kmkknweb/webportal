// Editor-only bootstrap for the already provisioned private staging folder.
function bindStaging(){
 return locked(()=>{
  const p=props()
  function one(it){
   check(it.hasNext(),'MISSING')
   const v=it.next()
   check(!it.hasNext()&&!v.isTrashed(),'AMBIGUOUS')
   check(v.getSharingAccess()===DriveApp.Access.PRIVATE&&!v.getEditors().length&&!v.getViewers().length,'SHARING')
   return v
  }
  const root=one(DriveApp.getRootFolder().getFoldersByName('ISMS staging'))
  const book=one(root.getFilesByName('ISMS staging DB'))
  const ss=SpreadsheetApp.openById(book.getId())
  for(const k of [...Object.keys(schema),'History']){
   const s=ss.getSheetByName(k)
   check(s&&s.getRange(1,1,1,2).getDisplayValues()[0].join(',')==='id,json','SCHEMA')
  }
  const ids={BOOK:book.getId(),ROOT:root.getId(),RESTRICTED:'true'}
  for(const k of ['Plans','Attachments','Snapshot'])ids[k]=one(root.getFoldersByName(k)).getId()
  for(const [k,v] of Object.entries(ids))check(!p.getProperty(k)||p.getProperty(k)===v,'CONFLICT')
  p.setProperties(ids,false)
  return 'Bound staging only'
 })
}
