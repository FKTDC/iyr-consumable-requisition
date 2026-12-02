# IYR Consumable – ฟอร์มเบิกวัสดุสิ้นเปลือง

หน้าเว็บ (GitHub Pages) + หลังบ้าน Google Apps Script ที่บันทึกลงชีต **IYR Consumable 2027**

```
index.html            หน้าฟอร์มเบิก
config.js             ใส่ URL ของ Apps Script
apps-script/Code.gs   โค้ดหลังบ้าน (วางใน Apps Script ของชีต ไม่ได้รันบน GitHub)
```

## 1. ตั้งค่า Apps Script
1. เปิดชีต IYR Consumable 2027 → **Extensions → Apps Script**
2. วางโค้ดจาก `apps-script/Code.gs` ลงใน `Code.gs` → Save
3. **Deploy → New deployment → Web app**
   - Execute as: **Me**
   - Who has access: **Anyone** (ต้องเป็น Anyone หน้าเว็บบน GitHub ถึงจะเรียกได้)
4. อนุญาตสิทธิ์ (Sheets + Drive) → คัดลอก URL ที่ลงท้ายด้วย `/exec`

## 2. ตั้งค่า GitHub
1. สร้าง repo ใหม่ อัปโหลดทุกไฟล์ในโฟลเดอร์นี้
2. แก้ `config.js` ใส่ URL `/exec` ใน `API_URL`
3. **Settings → Pages** → Source: *Deploy from a branch* → Branch: `main` / `(root)` → Save
4. รอ 1–2 นาที จะได้ลิงก์ `https://<user>.github.io/<repo>/`

## การแก้ไขภายหลัง
- **หน้าเว็บ**: แก้ไฟล์ใน GitHub แล้ว commit ได้เลย
- **Code.gs**: แก้แล้วต้อง **Deploy → Manage deployments → Edit → Version: New version** (URL เดิมใช้ต่อได้)
- **รายชื่อแผนก**: แก้ในแท็บ `Settings` คอลัมน์ A ของชีต
- **ชื่อแท็บตารางหลัก**: แก้ `MAIN_SHEET` ใน Code.gs

## ข้อมูลที่บันทึก
- แท็บ `Log`: Timestamp, เลขที่ใบเบิก, วันที่, กะ, แผนก, ผู้เบิก, รายการ, จำนวน, ลายเซ็น, ผู้จ่าย, สถานะ
- ลายเซ็นเก็บเป็นไฟล์ PNG ใน Google Drive โฟลเดอร์ "IYR Consumable – ลายเซ็น"

> หมายเหตุ: เว็บ GitHub Pages เป็นสาธารณะ (ยกเว้นใช้ GitHub Enterprise) ใครมีลิงก์ก็เปิดฟอร์มและส่งใบเบิกได้ อย่าใส่ข้อมูลลับใน repo
