# ทดสอบหลาย SKU แยกตาม Platform

## ทดสอบ HasHeader ใน v3.6.0

นำ source ปัจจุบันและ tests/modBatchTests.bas เข้า VBA project สำหรับพัฒนาที่แยกจาก production แล้ว Compile ก่อนรัน `GC_TestHeaderProcessing` ชุดนี้สร้าง workbook ใหม่ที่มีข้อมูลสมมติ ไม่เปิดหรือบันทึกทับไฟล์จริง และยังไม่ได้รันหรือ Compile ใน Excel ระหว่างการแก้ source รอบนี้

ตรวจทั้ง HasHeader=0/1 ในรอบเดียว, สำเนา Name A หลายช่องและช่องเดียว, ทุกชุดในแถวเดียว, Qty ที่ล้นไปแถวถัดไป, ชุดท้ายที่ไม่เต็ม, ชื่อเต็มใน NormalizedInput/สำเนาปกติ, OID เดิม, ชื่อไม่มีช่องว่าง, คำนำหน้าไทยติดชื่อ, ช่องว่างหัวท้าย/ซ้ำ, การเปลี่ยน flag แล้วบล็อก Load/Export และการปฏิเสธค่าว่าง ผิดรูปแบบ หรือ Name A=0 แต่ HasHeader=1 โดย fixtures ของชุดทดสอบเดิมเพิ่มคอลัมน์ HasHeader=0 แล้ว

ตรวจ XML ด้วยมือเพิ่มเติม: รัน Translate/Load ใหม่จาก workbook สมมติแล้ว Export ตรวจว่า N1_A3/N2_A3 เป็นคำแรก แต่ N1_A1/N1_A2 และทุกช่องของ TEST-FULL ยังเป็นชื่อเต็ม จากนั้นเปิดกับเทมเพลต Illustrator ที่ผูกตัวแปรตรงกัน ตรวจการตั้ง HasHeader ต่างกันในโหมด SKU เดียวด้วย โดยไม่รวมโมดูลทดสอบใน add-in สำหรับแจก

ชุดทดสอบนี้ยังไม่ได้รันใน Excel ระหว่างพัฒนา การเข้าถึง VBProject ผ่าน automation ใน session ทดสอบใช้ไม่ได้ Codex จึงไม่มีผล Compile หรือผลรันชุดทดสอบนี้ผ่าน automation ผู้ใช้แจ้งว่าทดสอบผ่านแล้วและอนุมัติ v3.5.0 เมื่อ 2026-10-31 แต่ไม่ได้ระบุว่าได้รันชุดทดสอบนี้ครบทุก assertion หรือไม่

ผู้ใช้แจ้งว่า workflow ใหม่ใช้งานได้และอนุมัติ v3.5.1 เมื่อ 2026-11-01 แต่ยังไม่มีผลรันชุดทดสอบนี้แยกราย assertion จาก Codex รายการตรวจครอบคลุมข้อมูลแถวแรกที่แถว 4 และการ Clear ทุก SKU/Load หลังไม่มีช่องเลือก SKU รวม SKU ที่ไม่มีใน input และกรณีมีชีตปลายทางหายต้องไม่ล้างชีตใด

## วิธีรันใน Excel

1. ใช้ Excel session แยกและสำเนา development ของ add-in ห้ามโหลดคู่กับ production เก็บต้นฉบับไว้ครบ ไม่ใช้ข้อมูลออร์เดอร์จริง
2. วาง source ใน `src/` ลงใน standard modules ชื่อเดิมให้ครบ ไม่สร้างโมดูลซ้ำ ไฟล์ source ส่วนใหญ่ไม่มี Attribute metadata จึงอย่าสมมติว่าการ Import จะคืนชื่อโมดูลเดิมโดยอัตโนมัติ ไม่ต้องเปลี่ยน Trust Center เพื่อรันชุดทดสอบผ่าน VBA editor ด้วยมือ
3. Import `tests/modBatchTests.bas` เป็น standard module `modBatchTests` ใช้เฉพาะ development ไม่รวมโมดูลทดสอบใน release
4. เลือก Debug → Compile VBAProject ก่อน จากนั้นรัน `GC_TestBatchProcessing` ระบบสร้าง workbook ใหม่ด้วยข้อมูลสมมติทั้งหมด ไม่มีการเปิดไฟล์ production หรือบันทึก workbook ทับไฟล์ใด
5. กดรับข้อความผลของแต่ละขั้น รวมข้อความ error ที่จงใจสร้าง ชุดทดสอบจะหยุดด้วย `BATCH TEST FAILED` หาก assertion ไม่ตรง หากครบจะแสดง `Batch assertions passed` และทิ้ง workbook สมมติไว้สำหรับทดสอบ XML ต่อ

Assertions ครอบคลุม SP กับ Shopee แบบไม่สนตัวพิมพ์/ช่องว่าง, TT กับ TikTok/Facebook, ALL รวมทุก platform และไม่ตรวจค่าในคอลัมน์ C, โครงสร้างใหม่ A2=Date, B2=Platform, หัวแถว 3 และข้อมูลแถว 4, การรวม Order ID + SKU ซ้ำ, SKU ต่างกันในออร์เดอร์เดียว, จำนวน explicit ตรง/ไม่ตรง, จำนวนที่ไม่ระบุ explicit, Raw Input ขัดแย้ง, จำนวนสำเนา NameA/NameB ต่างกันตาม SKU, OID/Barcode เป็นศูนย์, การตัดแถวตาม Set, หัว OID/BC ทั้ง `_` และ `-`, OID ยาวและศูนย์นำหน้า, Unicode, การบล็อกเมื่อเปลี่ยน platform, การตรวจทุกปลายทางก่อนล้าง, SKU ที่หาไม่พบ/ซ้ำใน Database และสถานะหลัง Load ผิดพลาด

## ตรวจด้วยมือเพิ่มเติม

- Source ปัจจุบันต้องกำหนด C2=`ALL` หรือ SKU จาก Database เพิ่มเติม ชุดทดสอบตั้ง C2=`ALL` สำหรับกรณีเดิม และเพิ่ม assertions สำหรับ SKU เดียว, การกรองร่วมกับ Platform, การข้าม Qty/Platform ผิดพลาดของ SKU อื่น, การล้างทุกชีต SKU ก่อนแปล, C2 ว่าง/ไม่พบ, ไม่มีข้อมูลตรงตัวกรอง, ชีตปลายทางหาย/ป้องกัน, การเปลี่ยน C2 แล้วบล็อก Load/Export และการกลับไป ALL ยังไม่ได้รัน assertions ที่เพิ่มใน Excel ระหว่างการแก้ source นี้
- ทดสอบ C2=`TEST-A` กับ B2=`SP` แล้ว Translate → Load → Export ต้องได้เฉพาะ `TEST-A.xml` และชีต TEST-B/TEST-IDLE ต้องว่าง ทดสอบ C2=`TEST-B` ต้องได้เฉพาะ `TEST-B.xml` เปลี่ยน C2 จาก SKU หนึ่งเป็นอีก SKU หรือ ALL หลัง Load แล้วลอง Export ต้องบล็อกก่อนแสดงหน้าต่างเลือกโฟลเดอร์ และต้อง Translate/Load ใหม่ก่อน
- รัน Export XML กับ workbook สมมติที่ชุดทดสอบทิ้งไว้ เลือกโฟลเดอร์ทดสอบ ต้องได้โฟลเดอร์รอบ SP ใหม่และไฟล์ `TEST-A.xml`, `TEST-B.xml` เท่านั้น การยกเลิกเลือกโฟลเดอร์ต้องไม่สร้างไฟล์ รันซ้ำต้องสร้างโฟลเดอร์ใหม่ ไม่เขียนทับ
- ตรวจ TEST-A.xml ว่าศูนย์นำหน้า OID, ภาษาไทย/จีน/เกาหลี/emoji อยู่ครบ และ `& < > " '` ถูก escape ถูกต้อง ตรวจบาร์โค้ดและการแปลง `||` เป็นขึ้นบรรทัดตามพฤติกรรมเดิม แล้วเปิดกับเทมเพลต Illustrator ที่ตรงกับหัวตัวแปร
- เปลี่ยน B2 เป็น TT ต้องบล็อก Export ก่อน Translate/Load ใหม่ หลังทำครบแล้วต้องได้เฉพาะข้อมูล TikTok/Facebook และ SHOP/FN ใช้ TT ห้ามนำผล SP เก่ามาปะปน
- เลือก B2=ALL แล้ว Translate/Load ใหม่ ต้องรวม Shopee, TikTok, Facebook และ platform ว่าง พร้อม SHOP/FN เป็น ALL และ Export ไปโฟลเดอร์ AutoLoad-ALL-...; ทดสอบเปลี่ยนจาก SP/TT เป็น ALL แล้ว Export ก่อน Translate/Load ใหม่ต้องถูกบล็อก
- ทดสอบ platform ที่ไม่ตรงเลยและ B2 ที่ไม่ใช่ SP/TT/ALL ต้องหยุดและไม่อนุญาตให้ใช้ normalized รอบเก่า การเลือก TT จะรวม platform ว่างตามนิยามค่าที่ไม่ใช่ Shopee
- แก้ A2 หรือสำเนา Database ระหว่าง Translate กับ Load/Export ต้องบังคับ Translate ใหม่ ทดสอบ Set=0, สำเนาติดลบ/ทศนิยม, สำเนาทั้งหมดเป็น 0, ชีตปลายทางหาย/ป้องกัน และหัว OID/BC ผิดตำแหน่ง ต้องหยุดก่อนล้างชีตปลายทาง
- ทดสอบสำเนา OID=2 ด้วยหัว OID ที่ไม่ซ้ำ, Barcode=0 และ NameC/NameD ที่มีหลายสำเนา เตรียมหัวชีตให้ตรงค่าตั้ง ตรวจ SKU/DATE/SHOP/FN ไม่ถูกเขียนทับ
- เพิ่มชีต SKU ที่มีข้อมูลเก่าแต่ไม่มี SKU นั้นใน input รอบที่เลือก เมื่อ Load ต้องไม่ถูกล้าง และต้องไม่ถูก Export; เมื่อ Clear Data ต้องถูกล้างหากอยู่ใน Database
- บันทึกและเปิดสำเนาทดสอบใหม่ ตรวจ CustomProperties คงอยู่ และ Load/Export ตรวจ platform ได้เหมือนเดิม ทดสอบจำนวน SKU มากพอให้ข้อมูลค่าตั้งยาวเกิน 200 ตัวอักษร
- ตรวจปุ่ม Ribbon เดิมทั้ง Translate, Load, Export, Clear Data และ version label ต้องแสดง GC AutoLoad v3.5.2 ไม่มีการสร้าง Ribbon XML ในงานนี้ Clear Data ล้างทุกชีต SKU ที่ระบุใน Database โดยไม่ต้อง Translate และไม่ขึ้นกับ Date/Platform เก็บหัวตารางและชีตที่ไม่ใช่ SKU ไว้ และต้อง Load ใหม่ก่อน Export
- เปรียบเทียบ parser กับ workflow เดิมด้วยข้อมูลสมมติ ทั้งชื่อเดี่ยว, หลายชื่อ, หลาย SKU ใน Raw Input และข้อความไทยที่มี marker บรรทัด

ถ้าทดสอบด้วย automation ในภายหลัง ต้องเข้าถึง VBA project object model ได้ อธิบายและขออนุญาตก่อนเปลี่ยนค่าความปลอดภัยใด ๆ การทดสอบด้วย VBA editor ด้วยมือไม่จำเป็นต้องเปิดสิทธิ์ automation นี้
