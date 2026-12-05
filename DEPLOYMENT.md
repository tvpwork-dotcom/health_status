# ติดตั้งศูนย์จัดการนำเข้า Excel

## 1. เตรียมไฟล์ Apps Script

ในโฟลเดอร์โครงการ ใช้ Node.js 22 ขึ้นไปเพื่อติดตั้ง SheetJS รุ่นที่ตรึงไว้ ทดสอบ และรวมไฟล์สำหรับ Deploy

```powershell
npm install --no-save --no-package-lock https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz
node --test tests/validation-tests.js
node tools/prepare-apps-script.cjs
```

โฟลเดอร์ `outputs/gas-deploy` มีไฟล์ Apps Script ทั้งชุด รวม `Dashboard.html` ที่สร้างจากหน้าเว็บจริง และ `VendorSheetJS.gs` จาก SheetJS 0.20.3 ตัวอ่านไฟล์ทำงานบนเซิร์ฟเวอร์ Apps Script

## 2. เตรียมชีตทดสอบและไฟล์สำรอง

1. สร้างสำเนา Google Sheets สำหรับทดสอบ ให้มี `KPI_FACT` และ `RANK_FACT` พร้อมหัวคอลัมน์และแถวตัวอย่างระดับสรุป คงลำดับหัวคอลัมน์ตามไฟล์ต้นทาง
2. สร้าง Google Sheets แยกสำหรับสำรองและประวัติ ตั้ง General access เป็น **Restricted** และแชร์เฉพาะ Gmail ใน Allowlist ที่ต้องใช้งาน ให้ผู้ที่นำเข้ามีสิทธิ์ Editor บนชีตต้นทางและชีตสำรอง
3. ชีตสำรองต้องอยู่ใน My Drive ของบัญชีแอดมิน ระบบตรวจสิทธิ์ไฟล์ก่อนใช้ และสร้าง `IMPORT_LOG` กับแท็บสำรองเมื่อบันทึกครั้งแรก

## 3. สร้างโครงการและตั้ง Script Properties

1. สร้างโครงการแบบ standalone ที่ [Google Apps Script](https://script.google.com/) นำไฟล์จาก `outputs/gas-deploy` ไปลงในโครงการ ตั้งชื่อไฟล์ตามต้นฉบับ รวม `Dashboard.html` และ `VendorSheetJS.gs` หากใช้ `clasp` ให้เปิด Apps Script API และตั้ง `rootDir` ไปยัง `outputs/gas-deploy` ก่อน `clasp push` [คู่มือ clasp](https://developers.google.com/apps-script/guides/clasp)
2. ใน **Project Settings → Show appsscript.json manifest file in editor** ใส่ manifest ที่จัดให้ เพิ่ม Advanced Google Services **Sheets v4** และ **Drive v3** หากใช้โครงการ Google Cloud แยก ให้เปิด Google Sheets API และ Google Drive API ในโครงการนั้นด้วย [คู่มือ Advanced Services](https://developers.google.com/apps-script/guides/services/advanced)
3. ใน **Project Settings → Script Properties** ตั้งค่าตามตาราง เก็บค่าเหล่านี้ใน Apps Script เท่านั้น

| Property | ค่า |
| --- | --- |
| `ADMIN_EMAILS` | Gmail แอดมินที่ได้รับอนุญาต คั่นหลายบัญชีด้วยจุลภาค |
| `SPREADSHEET_ID` | รหัสไฟล์ **ชีตทดสอบ** ในช่วงรับรองระบบ |
| `AUDIT_SPREADSHEET_ID` | รหัสชีตสำรองแบบ Restricted |
| `ENABLE_SHEET_UPDATES` | เริ่มต้น `false` สำหรับดูตัวอย่าง ตั้ง `true` เฉพาะโครงการทดสอบเมื่อต้องตรวจการเขียน |

## 4. Deploy และทดสอบ Google Sign-In

1. ไปที่ **Deploy → New deployment → Web app** ตั้ง **Execute as** เป็น **User accessing the web app** และ **Who has access** เป็น **Anyone with Google account** แล้ว Deploy คัดลอก URL ที่ลงท้ายด้วย `/exec` [คู่มือ Web App](https://developers.google.com/apps-script/guides/web)
2. เปิด URL ใน Chrome ใช้ Gmail ที่อนุญาตและยอมรับสิทธิ์บัญชีที่ Google แสดง ตรวจว่า Gmail นอก Allowlist เข้าศูนย์จัดการและเรียกคำขอนำเข้าไม่ได้
3. ทดสอบ `.xlsx` และ `.xls` ทั้งการเลือกไฟล์และลากวาง ตรวจไฟล์ที่ไม่มีชีตเป้าหมาย สูตร ปีนอกช่วง แถวซ้ำ และวันที่ไม่ถูกต้อง ตรวจ Dashboard ตัวอย่าง กดยกเลิกแล้วตรวจว่า Google Sheets ยังอยู่ในสถานะเดิม
4. ตั้ง `ENABLE_SHEET_UPDATES=true` ในโครงการทดสอบ ตรวจแจ้งจำนวนแถว กดยืนยัน แล้วตรวจ `IMPORT_LOG` และแท็บสำรอง ทดสอบคืนข้อมูลจากรายการล่าสุด เทียบแถวก่อนและหลัง ตรวจว่า GID ทั้งสองชีตคงค่าเดิม
5. ตรวจการออกจากระบบ ประวัติ และหน้าจอขนาดมือถือ ผู้ใช้ต้องให้สิทธิ์อีเมลแก่โครงการ ระบบจะปฏิเสธคำขอเมื่อ Google ไม่ส่งอีเมลบัญชีให้

## 5. เชื่อมเว็บจริงเมื่อการทดสอบผ่าน

1. เก็บ `main` ไว้เป็นจุดอ้างอิง และพัฒนาในสาขาแยก ทดสอบจากโครงการและชีตทดสอบก่อน Merge
2. สร้าง deployment และไฟล์สำรองสำหรับงานจริง กำหนด `SPREADSHEET_ID` เป็น `1im5lpNOdvOZBdxoghp33vfAGNnw6QBz16ev53EaZRgo` คง `ENABLE_SHEET_UPDATES=false` จนได้รับการยืนยันให้เปิดใช้การเขียนข้อมูลจริง
3. ใส่ URL `/exec` จริงจาก Apps Script ใน `content` ของ `<meta name="gas-admin-url" content="">` ใน `index.html` ทดสอบเมนูแอดมินก่อน Merge ไปที่ `main` หน้า GitHub Pages ใช้ URL เดิม

## การเขียนและคืนข้อมูล

- การดูตัวอย่างไม่เขียนชีตหรือประวัติ เซิร์ฟเวอร์ตรวจไฟล์จริงอีกครั้งก่อนเขียน และยกเลิกคำขอเมื่อข้อมูลต้นทางเปลี่ยนจากตอนดูตัวอย่าง
- Batch Update เขียนเฉพาะค่าช่องข้อมูลใน `KPI_FACT` และ `RANK_FACT` ตามชีตที่เลือก โดยรักษาหัวคอลัมน์ รูปแบบ และ GID เดิม แถวท้ายที่ไม่มีในไฟล์ใหม่จะถูกล้างเฉพาะค่าข้อมูล
- คำขอที่ถูกปฏิเสธทั้งชุดจะไม่มีการเขียนบางชีต หากการเชื่อมต่อขาดและตรวจสอบผลไม่ได้ ระบบใช้สถานะ `NEEDS_REVIEW` ให้เทียบต้นทางกับข้อมูลสำรองก่อนลองใหม่ รายการ `PENDING` ที่ค้างควรตรวจในลักษณะเดียวกัน [หลักการ Batch Update](https://developers.google.com/workspace/sheets/api/guides/batchupdate)
- `LockService` ควบคุมงานเขียนจาก Apps Script โครงการเดียวกัน ควรหยุดแก้ชีตโดยตรงระหว่างนำเข้าหรือคืนข้อมูล เพื่อให้การตรวจเทียบก่อนเขียนใช้สถานะล่าสุด
- ไฟล์และตัวอย่างมีเฉพาะข้อมูลระดับสรุป โปรดตรวจหมายเหตุและข้อความก่อนเผยแพร่ลงชีตสาธารณะ หลีกเลี่ยงการใส่ข้อมูลผู้ป่วยหรือข้อมูลส่วนบุคคล
