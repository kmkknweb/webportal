// Optional Apps Script integration. Not a replacement for the portal's token
// verifier, schema validation, audit, revision checks or document lock.
// Call only with a role resolved by the server for this request, never payload.role.
function requireIsmsV4Access_(serverRole, request) {
  if (!request || !['admin','operator','viewer'].includes(serverRole)) throw Error('AUTH')
  if (['list','file'].includes(request.action)) return
  if (serverRole === 'admin' && ['save','status','delete'].includes(request.action)) return
  if (serverRole === 'operator' && request.action === 'status' &&
      request.table === 'Equipment' && request.id && !request.upload && request.data &&
      Object.keys(request.data).every(function(k) {
        return ['status','found','issue','resolution'].includes(k)
      })) return
  throw Error('FORBIDDEN')
}

// Call under the existing write lock before updating Settings, passing live
// rows read by the backend. Reject stale creates even across two browsers.
function checkIsmsV4Pose_(request, equipment, settings) {
  if (request.action !== 'save' || request.table !== 'Settings') return
  var d = request.data || {}
  var stored = settings.find(function(row) {return row.id === request.id})
  var name = d.name || (stored && stored.name) || ''
  if (!name.startsWith('equipment-3d:')) return
  if (stored && stored.name !== name) throw Error('CONFLICT')
  if (!equipment.some(function(row) {return 'equipment-3d:' + row.id === name})) throw Error('NOT_FOUND')
  if (settings.some(function(row) {return row.name === name && row.id !== request.id})) throw Error('CONFLICT')
  var p = JSON.parse(d.value)
  if (!p || !p.plan) throw Error('PLAN')
  if (p.version !== 4) return // leave existing legacy client validation in place
  if (!['surface','floor','free','underground'].includes(p.mode)) throw Error('MOUNT')
  if (![p.width,p.sizeY,p.length].every(function(n){return Number.isFinite(n) && n >= .01 && n <= 100})) throw Error('SIZE')
  if (!p.confirmed && p.hidden === true) return
  if (![p.x,p.z,p.height,p.yaw,p.tilt].every(Number.isFinite) || Math.max(Math.abs(p.x),Math.abs(p.z)) > 150) throw Error('POSE')
  if (p.mode === 'surface' && (!Array.isArray(p.normal) || p.normal.length !== 3 ||
      !p.normal.every(Number.isFinite) || Math.abs(Math.hypot.apply(null,p.normal)-1)>.001)) throw Error('SURFACE')
  if (p.mode === 'floor' || p.mode === 'underground') {
    if (!Number.isFinite(p.ground)) throw Error('GROUND')
    if (p.mode === 'underground' && (![p.depth,p.lidX,p.lidZ,p.lidY].every(Number.isFinite) || p.depth < 0)) throw Error('DEPTH')
    var center=p.ground+(p.mode==='floor'?p.sizeY/2:-p.depth-p.sizeY/2)
    if (Math.abs(center-p.height) > .001) throw Error('HEIGHT')
  }
}
