# ทดลอง ISMS บน feature/isms

## ทดลองในเครื่อง
จาก root ของ branch ใช้ Node 24 รัน `node tests/local.cjs` เปิด http://127.0.0.1:4173/ ในเครื่องเดียวกัน ข้อมูลจำลองหายเมื่อปิด process ใช้เฉพาะข้อมูลทดสอบ ไม่มีการส่ง token จริง ห้ามเปิด test server สู่เครือข่ายหรือใช้กับไฟล์จริง ตัวเปิด viewer ต้องทดสอบใน staging ของ portal

1. เลือกรายการ → เพิ่มอุปกรณ์ ใส่ชื่อ ประเภท สถานะ แล้วบันทึกได้ทันที คลิกบัตรภาพรวมเพื่อกรอง
2. ตั้งค่า → หมวดและประเภท → ช่องข้อมูล กำหนดชนิดและหน่วย ตัวเลือกคั่นด้วย | ใช้ปิดใช้เพื่อเก็บค่าเดิม
3. เพิ่มผัง PNG/JPEG/WebP ไม่เกิน 4 MB ในตั้งค่า เพิ่มพื้นที่ด้วยจุดตามเข็มหรือทวนเข็ม เช่น [[0,0],[0.5,0],[0.5,0.5]] จุดเริ่มที่ซ้ายบน หน่วยเป็นสัดส่วนกว้างและสูง กำหนดพื้นที่ให้อุปกรณ์ในฟอร์ม
4. เปิดรายละเอียด → ปัก / ย้าย → เลือกผัง แตะตำแหน่ง ยืนยันหรือยกเลิก ลากและขยายได้ กดชื่อพื้นที่เพื่อดูอุปกรณ์และเอกสาร
5. เปลี่ยนสถานะพร้อมวันที่และอาการ ตรวจค่าก่อนและหลังในประวัติ เชื่อมอุปกรณ์ด้วยชนิดทิศทาง เลือกหลายปลายทางด้วย Ctrl หรือ Command รายการบันทึกทีละคู่ ตรวจผลก่อนลองซ้ำหากบางคู่ล้มเหลว
6. แนบรูปหรือ PDF ทีละไฟล์ เปิดจากชื่อแล้วกดลิงก์ที่ได้รับ เชื่อมแบบได้หลายหน้า viewer โดย viewer ตรวจสิทธิ์อีกครั้ง ยังไม่มี contract หน้าเอกสารเฉพาะ
7. ทดสอบด้วย node tests/server.cjs และ node tests/asset.cjs จากนั้น python tests/browser.py เมื่อมี Playwright Python และ /usr/bin/chromium ทดสอบในเครื่องแยกเท่านั้น

## ตั้งค่า Google หลังเจ้าของอนุญาต
- ใช้โปรเจกต์ standalone Apps Script ใหม่ส่วนตัว ใส่ Server.gs, Bind.gs และ Import.gs เปิด V8 สำหรับชุดที่สร้างแล้วต้องรัน bindStaging() ก่อน setup() เพื่อผูก BOOK, ROOT, Plans และ Attachments ที่ตรวจสิทธิ์แล้ว หากผูกไม่สำเร็จให้หยุดตรวจชื่อและสิทธิ์เพื่อป้องกันการสร้างซ้ำ ห้ามชี้ค่าเหล่านี้ไปของเดิม ตรวจสิทธิ์และจำนวนแถวหลัง setup ซ้ำ ข้อมูลแต่ละชีตเป็น id และ JSON ฟิลด์แบบกำหนดเองอยู่ใน Equipment.fields
- ตั้ง PORTAL เป็น URL /exec ที่ตรวจแล้วของระบบกลาง รับ POST text/plain รูปแบบ {action,args} ตรวจ getSettings ด้วย token ถูกและผิด ตรวจว่า result มีตัวระบุผู้ใช้ที่ผู้ใช้แก้เองไม่ได้ก่อนตั้ง IDENTITY เป็นชื่อ property นั้น และ ROLES เป็น JSON map จากตัวระบุไป admin หรือ operator หากไม่มีตัวระบุดังกล่าวต้องประสานเจ้าของ auth ก่อนเปิดเขียน ห้ามใช้ hours ชื่อแสดงผล หรือข้อมูลจาก browser เป็นสิทธิ์
- เมื่อ RESTRICTED=true (ค่าเริ่มต้น) ต้องผ่าน getSettings และมีรายชื่อใน ROLES จึงอ่านข้อมูลและไฟล์ใน staging ชุดเดียวกันได้ กำหนด viewer สำหรับผู้ดูเท่านั้น ใช้เฉพาะกลุ่มทดสอบที่ได้รับสิทธิ์ข้อมูลทั้งชุด operator เปลี่ยนสถานะและข้อมูลปัญหาได้ admin จัดการทะเบียนและไฟล์ ห้ามใช้ข้อมูลจริงก่อนตรวจขอบเขตการอ่านและการแชร์ Settings ใน workbook เป็นค่าทั่วไปเท่านั้น
- หลังได้สิทธิ์ deployment ให้สร้าง Web App version ใหม่สำหรับ staging แยกจาก production จำกัดการเข้าถึง ตรวจว่า browser และ UrlFetchApp รับ JSON จริงโดยไม่มีการ redirect ไป login ตั้ง endpoint ในสำเนา isms.js ส่วนตัวเท่านั้น วาง isms.html และ isms.js ร่วม origin กับสำเนา staging ของ portal และ logo.png ใช้ patch ใน staging/portal.patch กับสำเนาเท่านั้น (git apply --unidiff-zero) เปิด admin.html?next=isms.html ในแท็บเดียวกัน อย่าเปิดเผย token ผ่าน URL
- API ใช้ POST JSON ใน text/plain มี token และ action เท่านั้นสำหรับ list เพิ่ม table,id สำหรับ file ส่วน save/delete/status ใช้ table,id,rev,data และ upload {mime,body} เมื่อสร้างไฟล์ ส่ง body เป็น base64 ผลเป็น {ok,result} หรือ {ok:false,error} กรณี BUSY หรือ CONFLICT โหลดใหม่และตรวจเวอร์ชัน ห้ามส่งซ้ำโดยไม่ตรวจ
- assetmgmt ใช้ proxy เรียก hardware เลือก asset_tag แล้วใช้ hardware.id เป็น asset_id ตอนบันทึก ข้อเสนอ staging/assetmgmt.patch ให้ใช้ assetId เป็น asset_tag แบบตรงตัวหลัง loadAll ตรวจสำเนาปลายทางแยกหลัง auth ก่อนตั้ง maintenanceURL เป็น HTTPS ของ maintenance/maintenance.html ในสำเนา ISMS ตรวจว่า proxy อนุญาตการค้นหา รหัสผิดต้องไม่เลือกอะไร รหัสถูกต้องรอคนบันทึก ไม่มีการเปิด integration โดยค่าเริ่มต้น

## ย้ายข้อมูลและย้อนกลับ
1. ตั้ง CCTV_SOURCE เป็น ID ต้นทางอ่านอย่างเดียว ตั้ง IMAGE_indoor และ IMAGE_outdoor เป็น ID โฟลเดอร์ภาพที่ตรวจแล้ว ตรวจขนาดผังต้นฉบับและเทียบจุดจริงก่อนตั้ง VERIFIED_indoor และ VERIFIED_outdoor เป็น ID รายการ Plans ของ ISMS ห้ามใช้ผังรวมที่ยังไม่ได้ยืนยัน
2. ใช้ inspectCCTV() จาก editor ตรวจรายงานส่วนตัว จำนวนและประวัติที่จับคู่ไม่ได้ แก้ข้อผิดพลาดก่อน copyCCTV() ซึ่งคัดลอกเฉพาะรายการผ่านตรวจ ตรวจทีละตัว รวมถึงรูปและ % หาร 100 มุมว่างให้คงว่าง ต้นฉบับและเหตุการณ์เก็บใน legacy ส่วนตัว รายการที่เปลี่ยนจะรายงาน review difference ต้อง reconcile เอง ไม่เขียนทับ
3. ก่อนทดลองเขียน สำรอง workbook และไฟล์ staging ในที่ส่วนตัว เก็บ mapping ID และ deployment version ตรวจ restore ในชุดใหม่โดยแก้ file IDs ตามสำเนาและ Script Properties ทั้งชุด การเขียน History ก่อนข้อมูลจริงไม่เป็น transaction ตรวจ revision และไฟล์กำพร้าเมื่อบริการขัดข้อง หยุด deployment ทดสอบก่อน restore และทดสอบ list/file/role อีกรอบ
4. ก่อน cutover ต้องได้รับการตรวจรับ สำรองและเทียบ CCTV ล่าสุดอีกครั้ง ทดสอบเมนู allowlist redirect และ rollback ใน staging ก่อน หากมีปัญหาคง portal เดิมและถอน staging ห้ามลบ CCTV เดิม
