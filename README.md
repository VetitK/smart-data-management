# Smart Data Management · ชุดสอน (ข้อมูลกลาง + notebook รายวัน)

หลักสูตร "การพัฒนาทักษะการจัดการและตรวจสอบคุณภาพข้อมูลอสังหาริมทรัพย์อย่างเป็นระบบ" 4 วัน ตามเอกสารหลักสูตร 13 หน้า
**ข้อมูลทั้งหมดเป็นข้อมูลสมมติ** (ชื่อโครงการ บริษัท ตัวเลข) ไม่มีข้อมูลจริงของหน่วยงานใด

## โครงสร้าง

```
data/                       ข้อมูลกลาง (แจกผู้เรียนได้)
  housing_round_current_2569H1.xlsx    บ้านจัดสรร รอบนี้ 205 แถว (1 แถว = 1 ประเภทบ้านของโครงการ/เฟส)
  housing_round_previous_2568H2.xlsx   บ้านจัดสรร รอบที่แล้ว
  condo_round_current_2569H1.xlsx      อาคารชุด รอบนี้ 57 แถว (1 แถว = 1 อาคาร)
  condo_round_previous_2568H2.xlsx     อาคารชุด รอบที่แล้ว
  new_launch_db_2569H1.xlsx            ฐานข้อมูลโครงการเปิดขายใหม่
  reference_tables.xlsx                Settings, ช่วงราคา/พื้นที่ตามประเภท, บริษัท, จังหวัด, สถานะ, ชื่อถนน
  data_dictionary.xlsx                 พจนานุกรมข้อมูล
  day1_messy_example.xlsx              ตารางที่ไม่เป็น atomic (วันที่ 1)
  ocr_forms/form_001-006.png           ภาพแบบสอบถาม (วันที่ 4) ใบ 2, 4, 6 ใช้เลขไทย
  dummy/handout_a.xlsx                 Handout A ของคุณ Due (8 แถว ชื่อคอลัมน์จริง) สร้างด้วย build/gen_handout_a.py
notebooks/                  notebook อ้างอิงรายวัน (รันแล้ว มีผลลัพธ์ในตัว) · ฉบับผู้สอน
  Day1_Excel_and_Python_basics.ipynb
  Day2_Hybrid.ipynb                    วันที่ 2 แบบผสม: สอนด้วย Handout A → แบบฝึกหัดข้อมูลจริง (มีเฉลย + หมายเหตุผู้สอน)
  Day2_QC_rules_in_Python.ipynb
  Day3_Cleaning_and_round_comparison.ipynb
  Day4_OCR_and_full_pipeline.ipynb     (+ แบบทดสอบหลังอบรม 20 ข้อและเฉลย)
  qc_pipeline.py                       เครื่องมือ QC ไฟล์เดียว ใช้ซ้ำได้ทุกรอบ (= ระบบตรวจที่ส่งมอบหลังอบรม)
students/                   ฉบับผู้เรียน (แจกได้): ช่อง ___ แทนเฉลย ไม่มีผลลัพธ์ ไม่มีหมายเหตุผู้สอน
  Day2_Hybrid_student.ipynb            สร้างจากต้นฉบับเดียวกับ notebooks/Day2_Hybrid.ipynb (build/nb_day2_hybrid.py)
trainer/                    สำหรับวิทยากรเท่านั้น (อย่าแจก)
  answer_key.xlsx                      เฉลยข้อผิดพลาดที่ฝังไว้ทุกจุด
  Day1_Excel_QC_reference.xlsx         ไฟล์ Excel สาธิตสูตรตรวจ, Conditional Formatting, Data Validation, Summary
  ocr_forms_truth.csv                  ค่าจริงบนแบบสอบถามกระดาษ
outputs/                    รายงานที่ notebook สร้าง (ลบได้ รันใหม่ได้)
build/                      สคริปต์สร้างข้อมูลและ notebook (ไม่ต้องใช้ในห้อง)
```

## ข้อผิดพลาดที่ฝังไว้
- บ้านจัดสรร 88 จุด, อาคารชุด 13 จุด, ระดับโครงการ (เทียบรอบ/ฐานข้อมูลเปิดใหม่) 14 จุด, OCR 2 ใบ
- ครอบคลุมทุกข้อในรายการ QC ของเอกสาร: ความครบถ้วน · รูปแบบ (ล้านบาท, ปี พ.ศ., ตร.ม./ตร.ว., ตัวเลขเป็นข้อความ) · สถานะกับวันที่ · หมายเหตุขัดสถานะ · เฟส · เกณฑ์ 6 หน่วย · ผลรวมหน่วย 3 แบบ · ยอดขายสะสม/ใหม่ · การโอน (ที่ดินเปล่า, รายอาคาร) · วันก่อสร้าง · เนื้อที่ดินตามประเภท · ทศนิยม · ซ้ำ exact/fuzzy · การสะกดชื่อบริษัท/ถนน/เว็บไซต์ · ราคา/พื้นที่/หน้ากว้าง/ชั้น/ความสูง · เลขแบบสอบถามกับรหัสจังหวัด · เทียบรอบ · ฐานข้อมูลเปิดใหม่ · GPS
- `qc_pipeline.py` เจอครบทุกจุดและไม่ติดธงแถวที่ถูกเลย (ตรวจด้วย `build/verify.py` และ cell ท้ายแต่ละ notebook)

## ติดตั้ง (เครื่องที่ใช้อบรม)
```
pip install pandas openpyxl rapidfuzz jupyter
```
เฉพาะเครื่องวิทยากร (สาธิต OCR วันที่ 4): Tesseract + ภาษาไทย (`brew install tesseract tesseract-lang` บน Mac) และ `pip install pytesseract pillow`

## ก่อนแจก notebook ให้ผู้เรียน
ลบส่วน "สำหรับวิทยากร" ท้ายแต่ละ notebook (เทียบเฉลย) และเฉลยแบบทดสอบในวันที่ 4 · ไม่แจกโฟลเดอร์ `trainer/`

## เมื่อได้ข้อมูลจริงจากหน่วยงาน
1. เปลี่ยนชื่อคอลัมน์ให้ตรงกับไฟล์จริง (ดู `data_dictionary.xlsx`)
2. ใส่ช่วงสำรวจและเกณฑ์จริงในชีต Settings / Type_Ranges ของ `reference_tables.xlsx`
3. ชื่อบริษัททางการ → ชีต Companies · ตารางชื่อถนน → ชีต Road_Map

## ทีมผู้สอนและการแบ่งงาน (อัปเดต 20 ธ.ค. 2569)

| วัน | ผู้รับผิดชอบ | ไฟล์ |
|---|---|---|
| วันที่ 1 · Excel และ Python พื้นฐาน | คุณ Due (Rujipas) | ใส่ notebook/สไลด์ของวันที่ 1 ใน `day1/` และข้อมูลตัวอย่าง (dummy) ใน `data/dummy/` |
| วันที่ 2–4 · กฎ QC, การทำความสะอาด, OCR และ pipeline | คุณเวทิต | `notebooks/Day2–Day4`, `notebooks/qc_pipeline.py` |

### ข้อมูลที่ใช้ (แบบผสม)
- `data/dummy/` · **ข้อมูลตัวอย่างจากคุณ Due** ใช้สอนแต่ละกฎ เพราะรู้คำตอบล่วงหน้า
  - `handout_a.xlsx` จำลอง Handout A ของวันที่ 1 (คุณ Due) ทุกช่อง ได้ผลตรงกับเฉลยบนกระดาษ คุณ Due แทนที่หรือเพิ่มไฟล์ใน `data/dummy/` ได้เลย
- `data/real/ตัวอย่าง data ข้อมูลสำรวจQ1-Q369.xlsx` · **ข้อมูลสำรวจจริง** ปี 2569 Q1–Q3 (39,372 แถว × 123 คอลัมน์, 1 แถว = 1 ประเภทบ้าน/ระดับราคาในโครงการ) ผู้เรียนเปิดดูได้ ใช้ในส่วน "ข้อมูลจริง" ท้ายแต่ละวัน
  - ตัวช่วยอยู่ท้าย `notebooks/qc_pipeline.py` (`load_real`, `prepare_real`, `run_real_qc`, กฎใน `REAL_RULES`, เกณฑ์ใน `REAL_SETTINGS`) แยกจากกฎของข้อมูลฝึก
  - `load_real` เก็บสำเนา `outputs/*.pkl` ไว้อ่านเร็ว (ไม่ commit) · รายงาน: `outputs/real_day2_issues.xlsx`, `real_day3_review.xlsx`, `real_qc_report.xlsx`
- ไฟล์อื่นใน `data/` (housing/condo round, new_launch_db ฯลฯ) · ข้อมูลสมมติชุดเดิมที่มีข้อผิดพลาดฝังไว้ (`trainer/answer_key.xlsx`) ใช้ไปก่อนจนกว่าข้อมูลจาก `data/dummy/` จะพร้อม

### วิธีทำงานร่วมกัน
1. `git pull` ก่อนเริ่มทุกครั้ง
2. แก้เฉพาะไฟล์ของวันที่ตัวเองรับผิดชอบ เพื่อไม่ให้ชนกัน
3. ไฟล์ใหญ่เกิน 50 MB อย่า commit ให้วางบน NAS แล้วใส่ path ไว้ใน README แทน
