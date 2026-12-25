# ISMS — TASKS / Acceptance checklist
24 ธันวาคม 2569 | อ่าน MASTER_SPEC.md ก่อนเริ่ม
สถานะเริ่มต้น: ยังไม่เริ่ม implementation. เอกสารสองไฟล์เท่านั้น.
ใช้ branch feature/isms จาก main ล่าสุด. อัปเดต checklist พร้อมหลักฐาน commit/test และ blocker; ไม่ติ๊กงานที่ยังไม่ได้ทดสอบจริง.

## A. Audit และ staging
- [ ] ตรวจ repo, cctv.html, Code.gs, admin.html, plan-auth.js, systemsportal.html และ viewers; ระบุ API/auth/role/allowlist จริง
- [ ] ตรวจ schema CCTV/History, Drive files, plans, coordinates, วันที่ติดตั้งใน notes; ไม่แก้ต้นฉบับ
- [ ] ตรวจ assetmgmt maintenance flow, asset key, auth และ deep link contract
- [ ] วาง data model, API contract, permission matrix, migration/rollback และ config; ไม่เผย secrets/private files
- [ ] สร้าง branch แยกและไฟล์ isms.html / backend แยก; เตรียม staging login integration โดยไม่เปลี่ยน production

## B. Backend / database
- [ ] Setup workbook เดียวและ Drive root พร้อมชีตตาม spec; setup ซ้ำไม่ทำลายข้อมูล
- [ ] API CRUD อุปกรณ์, category/type, field definitions/values, plans, areas, relations, attachments, document links, history, settings
- [ ] Server-side auth ทุก endpoint, role checks, validation, locking, stable IDs, soft delete, audit
- [ ] ตรวจสิทธิ์ไฟล์/ขนาด/MIME และ upload/read จริง
- [ ] จัดทำ deployment guide, Script Properties/config, backup/restore
- [ ] ทดสอบ read/write persistence, invalid token, unauthorized admin, invalid IDs, concurrent updates, error handling

## C. Frontend
- [ ] Thai Noto Sans Thai, shrine theme/logo, responsive, version, loading/error/success
- [ ] Dashboard ข้อมูลจริงและ clickable filters
- [ ] Equipment list/search/filter, modal add/edit/delete, optional fields/position, group quantity
- [ ] Admin เพิ่มหมวด/ประเภท/fields/choices/units ได้โดยไม่แก้ code; disable ไม่ทำข้อมูลเก่าหาย
- [ ] ผังจริง normalized coordinates, layer/zone/status filters, zoom/pan/pinch, compact icons
- [ ] Add/move pin confirm/cancel; reopen/reload persistence; register without pin
- [ ] พื้นที่ clickable boundaries และรายการอุปกรณ์/เอกสาร
- [ ] Many-to-many typed relations, cross-system, forward/reverse, cabinet→breaker→spotlight, highlight/navigation on demand
- [ ] Quick status + issue/notes + history, CCTV สี/เลขเดิม
- [ ] หลายรูป/เอกสารต่ออุปกรณ์, เปิดไฟล์ตามสิทธิ์, link แบบเดิมหลายรายการ

## D. Asset integration
- [ ] Optional assetId/assetName editable; ไม่มีรหัสไม่ส่งข้อมูลและปิดปุ่มพร้อมเหตุผล
- [ ] มีรหัสส่งไป maintenance เดิมตาม contract จริง; preserve auth; ไม่ส่ง token ใน URL
- [ ] Valid ID preselect ถูกตัว, invalid ID แจ้งเตือนไม่เลือกผิด, ไม่ auto-submit
- [ ] ทดสอบ flow จริงใน staging; หากต้องแก้ assetmgmt ให้แยก branch/patch ขออนุมัติ
- [ ] ISMS ใช้ได้แม้ asset integration ไม่พร้อม; ไม่มีระบบซ่อม/ทรัพย์สิน/ค่าใช้จ่ายซ้ำ

## E. Migration
- [x] Copy CCTV ล่าสุดจากต้นฉบับแบบ read-only; ตรวจ 28 รายการเดิมและจำนวนปัจจุบัน
- [ ] Preserve IDs, zone, status, model, resolution, date, notes, images, coordinates, angle, history
- [ ] ตรวจพิกัดกับภาพจริง ไม่ใช้ composite ที่ไม่ผ่านตรวจ
- [ ] ตรวจข้อมูล/ภาพรายตัว; migration ซ้ำไม่เกิด duplicate; รายงานข้อผิดพลาด/ข้อมูลไม่ทราบ
- [ ] ทดสอบระบบเก่ายังทำงานได้โดยไม่เปลี่ยนข้อมูล

## F. Acceptance / handoff
- [ ] ทดสอบ browser desktop/mobile จริง: login, CRUD, refresh, search, filters, map, touch, area, relations, status, attachments, document links, asset handoff
- [ ] ทดสอบ backend จริงทุกฟังก์ชันหลัก ไม่ใช้ mock เป็นหลักฐาน production
- [ ] ตรวจไม่มีปุ่มหลอก ไม่มีข้อมูลสมมติใน production ไม่มี private data/secrets ใน repo
- [ ] รายงานผลทดสอบพร้อมหลักฐานและข้อจำกัด แยก automated vs manual vs not tested
- [ ] จัดทำคู่มือผู้ใช้/admin, deploy/config, backup/rollback และสิ่งที่เจ้าของต้องทำ
- [ ] ขอเจ้าของตรวจรับก่อน merge/deploy production
- [ ] หลังอนุมัติ backup และ reconcile CCTV ล่าสุด; ปรับ portal menu/login allowlist/redirect ตามแผน
- [ ] ตรวจ production และ rollback readiness; ห้ามลบระบบเดิมก่อนอนุมัติแยก

## Progress log
- เริ่มต้น: เอกสารข้อกำหนดและ checklist เท่านั้น ยังไม่มีการพัฒนาหรือทดสอบ ISMS
- Codex: บันทึกวันที่, งาน, commit, ผลทดสอบ, blocker, next action ที่นี่ทุกช่วง

- 2026-12-24 UTC • feature/isms จาก main 422e53b • audit source เท่านั้น ยังไม่ทดสอบ runtime. Code.gs เป็น certificate, CCTV ใช้ validate/getCameras/getHistory/listImages แยก พิกัด %; getSettings ยังไม่ยืนยัน identity/role, next ไม่รับ isms.html, maintenance ใช้ hardware.id ไม่มี query handler. ถัดไปสร้าง staging และทดสอบแยก.
- 2026-12-24 UTC • ต่อจาก 109bf82 • อ่าน Cameras/History A1:Z500 ผ่าน Drive แบบ read-only พบ 28 IDs ไม่ซ้ำ 14/14 ใช้งานไม่ได้ 1, x/y 0–100 และ imageId ครบ, angle ว่างทั้งหมด, notes มีคำติดตั้งและตัวเลข 28, History 12 แถว. ค้นลูก Indoor/Outdoor/Plans ไม่พบไฟล์ ต้องตรวจสิทธิ์/ภาพและวันที่รายตัวก่อน import. ไม่มีการเขียนต้นฉบับ.
- 2026-12-24 UTC • ac06f64 / eb36398 / fb2ae36 • node --check และ node tests/server.cjs ผ่าน (mock Apps Script) setup ซ้ำ, auth/role, invalid ID, busy, stale revision, status, MIME, reference และ soft delete. ยังไม่มี Google deployment. ถัดไป Chromium + map.
- 2026-12-24 UTC • fb24536 / f75d84c • Chromium headless 1280 และ 390 touch emulation ผ่าน python tests/browser.py หลัง sandbox ปิดกั้นรอบแรก. เพิ่ม/ค้น/เปลี่ยนสถานะ/เพิ่มผัง PNG จำลอง/แตะปัก/refresh ผ่าน ใช้ Node VM และ mock Google. ตรวจ metadata โดย imageId ได้ 28/28, รูปแบบวันที่ติดตั้ง ISO ใน notes ครบ 28 ยังไม่ตรวจเนื้อหาภาพกับผังจริง. รอสิทธิ์สร้าง Google staging และยืนยัน role.
- 2026-12-24 UTC • 89acbc8 / f4c643a เป็น patch เสนอเท่านั้น ไม่แตะ portal หรือ assetmgmt จริง. 226dd3a ทดสอบ node tests/asset.cjs ผ่าน exact tag/encoded input, ไม่ตรง, ซ้ำ, query ซ้ำ ด้วย proxy จำลอง. af05d0b เปิด node tests/local.cjs และตรวจ HTTP ที่ loopback ได้หน้าและ 9 หมวด หลัง sandbox ปิดกั้นครั้งแรก
- 2026-12-24 UTC • 9b8d2f2 / 56a099f / 0ae78ea / 279a99e / 747e12a • node tests/server.cjs ผ่านรวม dry-run, copy ซ้ำ, % และปิดข้อมูล legacy (fixture เท่านั้น). Chromium 1280/390 ผ่านซ้ำ รวม edit, attachment blob, viewer href, ยกเลิกย้าย, ตรวจ relation ไปกลับที่ 390. คู่มือ ISMS-STAGING.md 6ccc1da
- สถานะส่งต่อ • เปิดทดลองแบบจำลองในเครื่องได้ ยังไม่ผ่าน acceptance. รออนุญาต Google staging และสิทธิ์ Apps Script/deploy, ตรวจ identity จาก getSettings กับเจ้าของก่อนเปิดเขียน. ยังไม่ได้ทดสอบ login จริง, Sheets/Drive write, concurrency จริง, pinch มือถือจริง, ขอบเขตพื้นที่, admin fields ครบชนิด, viewer access, asset handoff จริง, backup/restore, legacy regression และตรวจรูปกับผัง. ยังไม่มีการย้ายข้อมูลจริงหรือ production. งานต่อไปตรวจสิทธิ์อ่านรายกลุ่ม, history การนำเข้าใน UI, ความครบถ้วนเมื่อเขียนล้มเหลว, ปรับ UI ตั้งค่าและทดสอบตาม A–F. ช่อง checklist ที่ยังไม่ผ่านทั้งข้อคงไว้.

- 2026-12-24 UTC • หลัง 1e58746 เจ้าของอนุญาต staging เท่านั้น สร้าง Drive ส่วนตัว ISMS staging พร้อม Plans, Attachments, Snapshot และ ISMS staging DB. ตรวจ parent และ shared=false. เขียน/อ่านกลับผ่าน Sheets connector ตรงครบ 11 ชีต 9 หมวด 29 ประเภท 38 audit. สำเนา Cameras 28 และ History 12 ตรงกับต้นฉบับ A1:Z500. พบผังจริงจาก list_folder แล้ว กำลังตรวจไฟล์. ยังไม่ได้ deploy Apps Script.
- 2026-12-24 UTC • f521b10 → 789f366 / 3092b68 / 6104266 / c4e380f / 78636f2 / 245eb3d • พบผังจาก list_folder ตรงสองชื่อใน viewer ข้อมูลจริง WebP 1536×1536 ทั้งคู่แม้นามสกุล PNG. ภาพกล้อง 28/28 เป็น WebP ตามลายเซ็นไฟล์. สำเนาส่วนตัวใน Snapshot ตรวจ parent, size, MIME และ shared=false. ยังไม่ได้ยืนยันภาพด้วยตาและตำแหน่งทีละจุด. ห้ามใช้ composite โดยเดา
- 2026-12-24 UTC • 14f2668 / 50ca582 / 9bbee3a / 6ff52cf • เขียน Google Sheets staging ผ่าน connector หลังตรวจฐานว่าง อ่านกลับเทียบทุกแถวตรงทั้งหมด Equipment 28 (14/14 ชำรุด 1), Attachments 28, History 94 (38 setup + 56 migration). ประวัติเดิม 12 อยู่ใน legacy.events ตรงรหัสครบ วันที่ ISO จาก notes 28 รายการ angle ว่างคงเดิม. ยังไม่ปักหมุด พิกัดเดิมเก็บใน legacy.camera. ไฟล์แนบอ้างอิงสำเนา Snapshot. ไม่แก้ต้นฉบับ
- ทดสอบ node tests/server.cjs ผ่านรวมปฏิเสธผู้ไม่มีรายชื่อ ตรวจ signature, ปฏิเสธ folder ผิด, วางหมุดหลังยืนยันและรันซ้ำไม่ซ้ำ (mock). node tests/asset.cjs และ Chromium 1280/390 ผ่านหลังปรับ WebP/สิทธิ์ ก่อนแก้ snapshot ล่าสุด. Bind.gs ผ่าน syntax เท่านั้น
- Blocker เป็นช่องทางเรียก Apps Script ไม่ใช่การรออนุมัติ staging. ไม่มี API สร้าง/แก้/Deploy Apps Script ใน connector ที่ต่ออยู่และไม่มี clasp ที่เชื่อมบัญชี. ขั้นต่อไปใช้ standalone project ส่วนตัวใหม่ ใส่ Server.gs, Bind.gs, Import.gs แล้ว bindStaging() ก่อน setup() เสมอ เพื่อใช้ฐานเดิมและ Snapshot. ตรวจ PORTAL/IDENTITY/ROLES จาก getSettings ด้วยสิทธิ์จริง คง RESTRICTED=true ทดสอบสิทธิ์และไฟล์ก่อนเปิด staging. ต้องเทียบภาพและพิกัดก่อน VERIFIED_* และ copyCCTV(). ยังไม่ deploy, ไม่แก้ production.
- 2026-12-24 UTC • d84b255 • ISMS-COPY.md แบ่งโค้ดเป็น 5 ส่วนสำหรับ Code.gs ในโปรเจกต์ใหม่ เพิ่ม startISMS() เรียก bindStaging และอ่านจำนวนโดยไม่เขียนชีต. รวม 5 กรอบผ่าน node --check และเทียบไฟล์บน GitHub ตรงกัน ยังไม่รันบน Google Apps Script รอตรวจ Execution log และสัญญา auth ก่อน deploy staging.

- 2026-12-24 UTC • ต่อจาก 998c8bf เจ้าของแจ้งว่า startISMS ผ่านใน Apps Script จริง ยังไม่ได้รับ log ยืนยันตัวเลข. ค้น getSettings extension:gs ใน webportal ไม่พบ implementation. admin.html ใช้ hours/folders ยังไม่ยืนยัน identity. รอตรวจส่วนคืนค่าจาก getSettings ของ Portal ก่อนกำหนด IDENTITY/ROLES คง RESTRICTED=true และยังไม่ deploy.

- ตรวจจุดเชื่อม Login ต่อจาก 604e5ca • admin.html และ plan-auth.js ใช้ deployment เดียวกัน แยกจาก CCTV. พบฐานข้อมูลชื่อเกี่ยวข้องใน Drive ยังไม่ยืนยันชื่อโปรเจกต์หรือการผูกชีต ต้องเทียบ Manage deployments ก่อนตรวจ getSettings. ไม่แก้ระบบเดิม.

- เจ้าของระบุบัญชี admin ใช้รหัสผ่านอย่างเดียว ตรวจ main/admin.html แล้ว login ส่ง args=[password] เก็บ portalToken ใน sessionStorage แล้วเรียก getSettings(token) ไม่พบชื่อผู้ใช้ใน POST ฝั่งหน้าเว็บ. คงหน้า login เดิม ไม่เพิ่ม username และไม่ขอรหัสผ่าน ไม่อนุมาน admin จาก token ทุกตัว. ยังไม่ได้ทดสอบ role บนเซิร์ฟเวอร์จริง.

- 2026-12-24 UTC • ต่อจาก 7609ee8 • ตรวจภาพจริง 1536² สองต้นฉบับ แยกกลุ่มสี (RGB max-min >24, dilation 2 px, >55 px) จับคู่พิกัดเดิมกับ centroid แบบไม่ซ้ำ พบ 14 กลุ่มภายในและ 19 ภายนอก ระยะสูงสุด 5.5 และ 14.5 px ตามลำดับ ไม่ใช่หลักฐานยืนยันเลขกล้อง. คัดลอกผังจาก Snapshot ไป Plans ส่วนตัวและเขียนแถว review แยก 14+14 จุด ตรวจอ่านกลับ Plans 2 และ History 96 ตรงกัน ไม่ตั้ง VERIFIED_* ไม่เปลี่ยน Equipment/ต้นฉบับ. รอทดสอบโหมดซ้อนหมุดและสิทธิ์ Login.

- 2026-12-24 UTC • e74ceb7 / 2a1a05c / d0e9799 / ff7020e / 57169d4 / ca13748 • overlay ตรวจผังแยกจากหมุดจริง ห้ามเขียนลง review บน server รุ่นใหม่. Chromium 1280 และ 390 ผ่านซ่อน/แสดงและเปิดรายละเอียดบน fixture รวม regression เดิม. node tests/server.cjs, tests/check-files.cjs, tests/asset.cjs ผ่าน mock รวม 28 ภาพ 2 ผัง 28 จุดและปฏิเสธพิกัดไม่ตรง. ส่วน 1–6 รวมผ่าน node --check. รอเจ้าของรัน checkISMSFiles จากส่วน 6 บน Google จริง ใช้กับ 5 ส่วนเดิมได้เฉพาะการตรวจ ก่อน Deploy อัปเดตส่วน 2/3 ด้วย
- 649ea83 / b3f6ebf / 05c54e1 • node tests/portal-check.cjs ผ่าน redaction และ route จำลอง สร้างและตรวจ syntax สำเนา admin จริงผ่านหลังจำกัดการแทนที่เฉพาะ start(). วิธีตรวจเมื่อมีสภาพแวดล้อมส่วนตัว ใช้ node staging/build-portal.cjs จาก checkout เพื่อสร้างสำเนาชั่วคราว เปิด admin.html?next=isms-check ใน origin ทดสอบส่วนตัว ตรวจเฉพาะชื่อและชนิดฟิลด์ ไม่ใช้รายงานนี้อนุมัติสิทธิ์. ยังไม่ทดสอบ auth จริง ไม่แก้ระบบเดิม ไม่ deploy.

- 2026-12-25 UTC • เจ้าของแจ้งว่า checkISMSFiles ผ่านใน Apps Script จริง ไม่ได้รับ log รายตัว ผลนี้ยังไม่ยืนยันตำแหน่งบนภาพด้วยสายตา
- f633fe9 / 6e3c500 / d54e4c2 • สร้าง ISMS-review.html สำหรับตรวจออฟไลน์ในโฟลเดอร์ส่วนตัว ISMS staging จากข้อมูล Plans และ Equipment ของ staging. ตรวจไฟล์ที่อัปโหลดตรงทุก byte และสิทธิ์ owner เท่านั้น. GitHub มีเฉพาะ template ตัวสร้างและชุดทดสอบ. Chromium บล็อก file URL ในเครื่องทดสอบ จึงทดสอบเนื้อหา HTML ในหน่วยความจำแบบ offline ที่ 1280/390 ผ่านทั้ง 2 ผัง 28 ปุ่มต่อขนาด ตรวจแสดงจุดที่เลือกใน viewport และซ่อนหมุดได้. รอตรวจด้วยตาโดยเจ้าของ ระบุเลขจุดคลาดเคลื่อน ยังไม่แก้พิกัด ไม่เปิดเว็บ ไม่ deploy. งาน auth และ asset handoff จริงยังค้าง
