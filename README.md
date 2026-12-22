# โหลเงิน

เว็บแอปรายรับรายจ่ายของครอบครัว บันทึก วางแผน และตั้งเป้าออมร่วมกัน

- **หน้าเว็บ** อยู่บน GitHub Pages
- **ข้อมูลและการตรวจ PIN** อยู่ใน Google Apps Script และ Google ชีตของเจ้าของ

ข้อมูลการเงิน รูป และรหัสไม่ได้เก็บใน repo นี้

## ไฟล์

| ไฟล์ | หน้าที่ |
|---|---|
| `index.html` | หน้าเว็บสำหรับ GitHub Pages |
| `api.js` | เชื่อมหน้าเว็บกับ Apps Script |
| `bg.webp`, `icon-*.png`, `manifest.webmanifest` | ภาพพื้นหลังและไอคอนบนหน้าจอมือถือ |
| `gas/Code.gs` | ระบบหลังบ้าน วางใน Apps Script |
| `gas/Index.html`, `gas/Bg.html` | หน้าเว็บสำหรับเปิดจาก Apps Script โดยตรง |

## ติดตั้ง

### 1. Google Apps Script

1. สร้าง Google ชีต แล้วเปิด **ส่วนขยาย > Apps Script**
2. วาง `gas/Code.gs` และสร้างไฟล์ HTML ชื่อ `Index` กับ `Bg` จากโฟลเดอร์ `gas`
3. ที่ **บริการ (Services)** เพิ่ม **Drive API v3** ถ้าต้องการอ่านสลิป
4. รีเฟรชชีต เลือกเมนู **โหลเงิน** ทำข้อ 1 ถึง 3
5. **Deploy > New deployment > Web app** ตั้ง Execute as: **Me** และ Who has access: **Anyone**
6. คัดลอกลิงก์ที่ลงท้ายด้วย `/exec`

### 2. GitHub Pages

1. อัปโหลดไฟล์ทั้งหมดไว้ชั้นบนสุดของ repo
2. **Settings > Pages > Deploy from a branch** เลือก `main` และ `/ (root)`
3. เปิด `https://ชื่อผู้ใช้.github.io/ชื่อ-repo/` แล้ววางลิงก์ `/exec` ครั้งเดียวต่อเครื่อง

ส่งให้ครอบครัวโดยไม่ต้องวางเอง: เติม `#s=รหัส` ท้ายลิงก์ โดยรหัสคือส่วนที่อยู่ระหว่าง `/s/` กับ `/exec`

## อัปเดต

- แก้หน้าเว็บ: อัปโหลด `index.html` ใหม่ GitHub Pages จะอัปเดตเอง
- แก้ `Code.gs`: วางใน Apps Script แล้ว **Deploy > Manage deployments > แก้ไข > New version** ลิงก์เดิมยังใช้ได้

## ห้ามใส่ใน repo

- ลิงก์ `/exec` หรือลิงก์ที่มี `?key=` (ลิงก์ส่วนตัวใน MacroDroid)
- PIN ไฟล์ส่งออกของ Google ชีต สลิป หรือภาพครอบครัว
