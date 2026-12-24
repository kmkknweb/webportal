// Run from the editor only. No writes, credentials or file identifiers in the log.
function checkISMSFiles() {
  const db = readDB()
  const rows = k => db[k].filter(r => !r.deleted)
  const ids = new Set(rows('Equipment').map(r => r.id))
  const report = {photos:0, plans:0, points:0, failures:0}
  const linked = new Set(), pins = new Set()
  for (const k of ['Attachments','Plans']) {
    for (const r of rows(k)) {
      if (k === 'Attachments' ? !r.snapshot : !r.review) continue
      try {
        const parent = folder(k === 'Plans' ? 'Plans' : 'Snapshot')
        const f = DriveApp.getFileById(r.file)
        check(!f.isTrashed() && f.getParents().next().getId() === parent.getId())
        check(f.getSize() > 0 && f.getSize() <= 4000000)
        const b = f.getBlob().getBytes()
        verify('Plans', detectedMime(b, f.getMimeType()), b)
        if (k === 'Attachments') {
          check(ids.has(r.equipment) && !linked.has(r.equipment))
          linked.add(r.equipment)
          report.photos++
        } else {
          const points = JSON.parse(r.review)
          check(points.length === 14)
          for (const [id,x,y] of points) {
            const camera = find(db,'Equipment',id).legacy.camera
            check(!pins.has(id) && r.id === 'review-' + camera.zone)
            check(unit(x) && unit(y) && x === camera.x/100 && y === camera.y/100)
            pins.add(id)
          }
          report.points += points.length
          report.plans++
        }
      } catch (error) { report.failures++ }
    }
  }
  console.log(JSON.stringify(report))
  check(report.photos === 28 && report.plans === 2 && report.points === 28 &&
    !report.failures && [...pins].every(id => linked.has(id)), 'CHECK_FAILED')
}
