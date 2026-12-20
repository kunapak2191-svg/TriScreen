# TriScreen Deck Presenter Pro (v1.0.0)

โปรแกรมควบคุมสไลด์ PDF และ PowerPoint (`.ppt`, `.pptx`, `.pptm`, `.ppsx`, `.pps`) แบบ **3 หน้าจอ** สำหรับงานอีเวนต์ งานประชุม และห้องคอนโทรลสด

## โครงสร้าง 3 หน้าจอ
- **จอ 1 (Control Console & Queue):** จัดคิวไฟล์จากหลายโฟลเดอร์ (ลากวางไฟล์หรือทั้งโฟลเดอร์ได้), บันทึก/โหลด Show Queue (`.json`), ดู Preview + Next Slide, Slide Strip ด้านล่าง, แก้ไขโน้ตผู้บรรยายสด และตั้งเวลา
- **จอ 2 (Program Output - Fullscreen):** แสดงผลเต็มจอไร้ขอบ ซ่อนเคอร์เซอร์ รองรับ `FIT/FILL`, `CUT/FADE 250ms`, `Blackout (B)`, `Whiteout (W)`, และ `Freeze (F)`
- **จอ 3 (Speaker View - Confidence Monitor):** แสดงสไลด์ปัจจุบัน (Live), สไลด์ถัดไป (ถ้าอยู่หน้าสุดท้ายจะ Peek หน้าแรกของไฟล์ถัดไปให้อัตโนมัติ), โน้ตผู้บรรยายปรับขนาดได้, นาฬิกาจริง, Elapsed และ Countdown (เปลี่ยนสีเหลือง ≤5 นาที, กะพริบแดง ≤1 นาที)

## วิธีเปิดใช้งาน (Windows)
1. แตกไฟล์ ZIP ทั้งโฟลเดอร์
2. ดับเบิลคลิก `run_app.bat` (จะสร้าง `.venv`, ติดตั้งแพ็กเกจ และเปิดโปรแกรมให้ทันที)
   - หรือติดตั้งเอง: `pip install -r requirements.txt` แล้วรัน `python triscreen_presenter.py`

## วิธี Build เป็นไฟล์ `.exe` พร้อมไอคอน
- **ในเครื่อง Windows:** ดับเบิลคลิก `build_exe.bat` → ได้ไฟล์ `dist\TriScreen_Presenter.exe`
- **ผ่าน GitHub Actions:** Push โฟลเดอร์นี้ขึ้น GitHub (มีไฟล์ `.github/workflows/build-windows.yml` เตรียมไว้แล้ว) → ดาวน์โหลด Artifact ทั้งแบบ OneFile และ OneDir

## การเปิดไฟล์ PPT / PPTX ข้ามโฟลเดอร์
- บน Windows ที่มี Microsoft PowerPoint โปรแกรมใช้ `DispatchEx("PowerPoint.Application")` แบบแยก instance เพื่อแปลงเป็น PDF ความคมชัดสูง + ดึง Speaker Notes อัตโนมัติ โดยไม่ปิด PowerPoint ที่คุณเปิดค้างไว้
- บน macOS / Linux หรือ Windows ที่ไม่มี PowerPoint สามารถติดตั้ง **LibreOffice** เพื่อใช้แปลงไฟล์อัตโนมัติได้
- ไฟล์ที่แปลงแล้วจะถูกแคชไว้ที่ `%LOCALAPPDATA%\TriScreenDeckPresenter\cache` ทำให้เปิดซ้ำในคิวเดิมได้ทันที

## คีย์ลัด & การใช้กับ Clicker (DSAN Cue System / Remote)
| ปุ่ม | คำสั่ง |
|---|---|
| `→` / `↓` / `PageDown` / `Space` | สไลด์ถัดไป |
| `←` / `↑` / `PageUp` / `Backspace` | สไลด์ก่อนหน้า |
| `Home` / `End` | สไลด์แรก / สไลด์สุดท้าย |
| `Enter` (ขณะ Freeze) | ส่งสไลด์ที่ Cue ขึ้นจอ 2 ทันที (TAKE LIVE) |
| `B` | Blackout (จอดำ) |
| `W` | Whiteout (จอขาว) |
| `F` | Freeze (ค้างภาพจอ 2 เพื่อกดดูสไลด์อื่นล่วงหน้า) |
| `F5` | เปิด / ปิดสัญญาณจอ 2 และจอ 3 |
| `Esc` | ปลด Blackout/Whiteout หรือปิดจอ Output |

## หมายเหตุไฟล์ไอคอน
- `app_icon.ico` — ไอคอน Windows ครบ 7 ขนาด (`16` ถึง `256` px)
- `app_icon.png` — ไอคอน PNG โปร่งใส `512×512` px
- หากต้องการเปลี่ยนไอคอนเป็นรูป PNG อื่น รัน `python generate_icon.py ไฟล์รูปของคุณ.png`
