// Include only in a private staging copy of admin.html.
function showISMSCheck(settings) {
  const report = document.createElement('section')
  const title = document.createElement('h2')
  title.textContent = 'ตรวจการเชื่อมต่อ ISMS · Staging'
  const result = document.createElement('pre')
  const lines = ['getSettings ผ่าน']
  for (const key of ['id','userId','username','user','email','sub','subject','role','isAdmin']) {
    if (!Object.hasOwn(settings,key)) continue
    const value = settings[key]
    lines.push(key + ' · ' + (typeof value === 'string' && value.trim() ? 'มีข้อความ' : typeof value))
  }
  lines.push(lines.length === 1 ? 'ไม่พบช่องระบุตัวตนที่รู้จัก' : 'ต้องตรวจแหล่งที่มาของข้อมูลก่อนกำหนดสิทธิ์')
  result.textContent = lines.join('\n')
  report.append(title,result)
  document.body.replaceChildren(report)
}
