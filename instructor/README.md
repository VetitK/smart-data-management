# Smart Data Management · ฉบับผู้สอน

หลักสูตร "การพัฒนาทักษะการจัดการและตรวจสอบคุณภาพข้อมูลอสังหาริมทรัพย์อย่างเป็นระบบ" 4 วัน ตามเอกสารหลักสูตร 13 หน้า
ข้อมูลใน `data/practice/` เป็นข้อมูลสมมติ · `data/real/` เป็นข้อมูลสำรวจจริงของลูกค้า

## โครงสร้าง (จัดใหม่ 21 ธ.ค. 2569)

ผู้เรียนเห็นแค่ `data/` และ `day1/`–`day4/` · ทุกอย่างของผู้สอนอยู่ใน `instructor/`

```
data/dummy/handout_a.xlsx       Handout A ของคุณ Due (8 แถว ชื่อคอลัมน์จริง)
data/real/                      ข้อมูลสำรวจจริง 2569 Q1–Q3 (39,372 แถว × 123 คอลัมน์)
data/practice/                  ข้อมูลฝึกสมมติที่มีข้อผิดพลาดฝังไว้
  housing_round_current_2569H1.xlsx / housing_round_previous_2568H2.xlsx   บ้านจัดสรร รอบนี้ 205 แถว / รอบที่แล้ว
  condo_round_current_2569H1.xlsx / condo_round_previous_2568H2.xlsx       อาคารชุด รอบนี้ 57 แถว / รอบที่แล้ว
  new_launch_db_2569H1.xlsx · reference_tables.xlsx · data_dictionary.xlsx · day1_messy_example.xlsx
data/ocr_forms/                 ภาพแบบสอบถามสมมติ 6 ใบ (ใบ 2, 4, 6 ใช้เลขไทย) + ocr_text.csv
day1/Day_1.ipynb                วันที่ 1 ของคุณ Due (+ handout_a.xlsx)
day2/Day2.ipynb                 วันที่ 2 ฉบับผู้เรียน (ช่อง ___) + quiz_day2.py (ตัวตรวจ Quiz เก็บคำตอบเป็น hash)
day3/ day4/                     ฉบับผู้เรียนยังไม่ได้ทำ (README บอกว่าจะเพิ่มก่อนเรียน)
dayN/outputs/                   ไฟล์ที่ notebook บันทึก (ไม่ commit)

instructor/
  Day2_Easy.ipynb               วันที่ 2 ฉบับผู้สอน (แผนหลัก: ทวน → Python พื้นฐาน → Handout A → ทำความสะอาด/วิเคราะห์ → AI → ข้อมูลจริง → Quiz 45 นาที)
  Day2_Hybrid.ipynb (+ _student)  วันที่ 2 แบบเดิม เน้นกฎ QC เต็มรูป (สำรอง หรือย้ายไปวันที่ 3)
  Day1_Excel_and_Python_basics.ipynb · Day2_QC_rules_in_Python.ipynb   ฉบับข้อมูลฝึกสมมติ (สำรอง)
  Day3_Cleaning_and_round_comparison.ipynb · Day4_OCR_and_full_pipeline.ipynb (+ แบบทดสอบหลังอบรม 20 ข้อและเฉลย)
  qc_pipeline.py                เครื่องมือ QC ไฟล์เดียว (= ระบบตรวจที่ส่งมอบหลังอบรม) · ai_lab.py ตัวช่วยแล็บ AI
  answer_keys/                  answer_key.xlsx · Day1_Excel_QC_reference.xlsx · ocr_forms_truth.csv (อย่าแจก)
  build/                        สคริปต์สร้างข้อมูลและ notebook · verify.py ตรวจว่า qc_pipeline เจอข้อผิดพลาดครบ
  outputs/                      รายงานที่ notebook ฉบับผู้สอนสร้าง (ไม่ commit)
```

**สร้างใหม่/รันใหม่:** `.venv/bin/python instructor/build/nb_day2_easy.py && .venv/bin/python instructor/build/run_nb.py Day2_Easy.ipynb`
(builder ทุกตัวอยู่ใน `instructor/build/` · `run_nb.py` รัน notebook ใน `instructor/` · วันที่ 4 ต้องรันบนเครื่องที่มี Tesseract)

## ข้อผิดพลาดที่ฝังไว้
- บ้านจัดสรร 88 จุด, อาคารชุด 13 จุด, ระดับโครงการ (เทียบรอบ/ฐานข้อมูลเปิดใหม่) 14 จุด, OCR 2 ใบ
- ครอบคลุมทุกข้อในรายการ QC ของเอกสาร: ความครบถ้วน · รูปแบบ (ล้านบาท, ปี พ.ศ., ตร.ม./ตร.ว., ตัวเลขเป็นข้อความ) · สถานะกับวันที่ · หมายเหตุขัดสถานะ · เฟส · เกณฑ์ 6 หน่วย · ผลรวมหน่วย 3 แบบ · ยอดขายสะสม/ใหม่ · การโอน (ที่ดินเปล่า, รายอาคาร) · วันก่อสร้าง · เนื้อที่ดินตามประเภท · ทศนิยม · ซ้ำ exact/fuzzy · การสะกดชื่อบริษัท/ถนน/เว็บไซต์ · ราคา/พื้นที่/หน้ากว้าง/ชั้น/ความสูง · เลขแบบสอบถามกับรหัสจังหวัด · เทียบรอบ · ฐานข้อมูลเปิดใหม่ · GPS
- `qc_pipeline.py` เจอครบทุกจุดและไม่ติดธงแถวที่ถูกเลย (ตรวจด้วย `instructor/build/verify.py` และ cell ท้ายแต่ละ notebook)

## ติดตั้ง (เครื่องที่ใช้อบรม)
```
pip install pandas openpyxl rapidfuzz jupyter
```
เฉพาะเครื่องวิทยากร (สาธิต OCR วันที่ 4): Tesseract + ภาษาไทย (`brew install tesseract tesseract-lang` บน Mac) และ `pip install pytesseract pillow`

## ก่อนแจก notebook ให้ผู้เรียน
ลบส่วน "สำหรับวิทยากร" ท้ายแต่ละ notebook (เทียบเฉลย) และเฉลยแบบทดสอบในวันที่ 4 · ไม่แจกโฟลเดอร์ `instructor/`
วันที่ 3–4 ยังไม่มีฉบับผู้เรียน: ลบ cell "ตัวอย่างคำตอบแบบที่ AI มักให้" และหมายเหตุผู้สอนในแล็บ AI ด้วย (วันที่ 2 ใช้ `day2/Day2.ipynb` ได้เลย)

## แล็บ AI vs เขียนเอง (วันที่ 2–4)
แต่ละวันมีแล็บ 35 นาที: โจทย์เดียว ผู้เรียนเขียนเองและถาม AI แชตสาธารณะ (ChatGPT / Gemini / Claude) แล้วตรวจทั้งสองคำตอบกับคำตอบที่เชื่อถือได้ด้วย `instructor/ai_lab.py` · วันที่ 2 สถานะทั้งโครงการ (15.25–16.00) · วันที่ 3 ราคาต่อ ตร.ม. (14.30–15.05) · วันที่ 4 ดึงตัวเลขจากข้อความ OCR (09.15–09.50) · **กติกาความปลอดภัยข้อมูล: ห้ามวางแถวข้อมูลสำรวจจริง ไฟล์ Excel หรือภาพแบบสอบถามลงใน AI สาธารณะ วางได้เฉพาะชื่อคอลัมน์ ความหมายของคอลัมน์ และข้อมูลตัวอย่างสมมติ (Handout A)** cell สร้าง prompt จึงใส่แค่สิ่งเหล่านี้ · ฉบับผู้สอนมี "ตัวอย่างคำตอบแบบที่ AI มักให้" (แต่งขึ้นเพื่อการสอน มีจุดผิดจริง) ใช้สาธิตเมื่อไม่มีอินเทอร์เน็ต · cell ของแล็บสร้างจาก `instructor/build/nb_ai_lab.py`

## เมื่อได้ข้อมูลจริงจากหน่วยงาน
1. เปลี่ยนชื่อคอลัมน์ให้ตรงกับไฟล์จริง (ดู `data/practice/data_dictionary.xlsx`)
2. ใส่ช่วงสำรวจและเกณฑ์จริงในชีต Settings / Type_Ranges ของ `reference_tables.xlsx`
3. ชื่อบริษัททางการ → ชีต Companies · ตารางชื่อถนน → ชีต Road_Map

## ทีมผู้สอนและการแบ่งงาน (อัปเดต 20 ธ.ค. 2569)

| วัน | ผู้รับผิดชอบ | ไฟล์ |
|---|---|---|
| วันที่ 1 · Excel และ Python พื้นฐาน | คุณ Due (Rujipas) | ใส่ notebook/สไลด์ของวันที่ 1 ใน `day1/` และข้อมูลตัวอย่าง (dummy) ใน `data/dummy/` |
| วันที่ 2–4 · กฎ QC, การทำความสะอาด, OCR และ pipeline | คุณเวทิต | `instructor/` (ฉบับผู้สอน) และ `day2/`–`day4/` (ฉบับผู้เรียน), `instructor/qc_pipeline.py` |

### ข้อมูลที่ใช้ (แบบผสม)
- `data/dummy/` · **ข้อมูลตัวอย่างจากคุณ Due** ใช้สอนแต่ละกฎ เพราะรู้คำตอบล่วงหน้า
  - `handout_a.xlsx` จำลอง Handout A ของวันที่ 1 (คุณ Due) ทุกช่อง ได้ผลตรงกับเฉลยบนกระดาษ คุณ Due แทนที่หรือเพิ่มไฟล์ใน `data/dummy/` ได้เลย
- `data/real/ตัวอย่าง data ข้อมูลสำรวจQ1-Q369.xlsx` · **ข้อมูลสำรวจจริง** ปี 2569 Q1–Q3 (39,372 แถว × 123 คอลัมน์, 1 แถว = 1 ประเภทบ้าน/ระดับราคาในโครงการ) ผู้เรียนเปิดดูได้ ใช้ในส่วน "ข้อมูลจริง" ท้ายแต่ละวัน
  - ตัวช่วยอยู่ท้าย `instructor/qc_pipeline.py` (`load_real`, `prepare_real`, `run_real_qc`, กฎใน `REAL_RULES`, เกณฑ์ใน `REAL_SETTINGS`) แยกจากกฎของข้อมูลฝึก
  - `load_real` เก็บสำเนา `instructor/outputs/*.pkl` ไว้อ่านเร็ว (ไม่ commit) · รายงาน: `instructor/outputs/real_day2_issues.xlsx`, `real_day3_review.xlsx`, `real_qc_report.xlsx`
- `data/practice/` (housing/condo round, new_launch_db ฯลฯ) · ข้อมูลสมมติชุดเดิมที่มีข้อผิดพลาดฝังไว้ (`instructor/answer_keys/answer_key.xlsx`) ใช้ไปก่อนจนกว่าข้อมูลจาก `data/dummy/` จะพร้อม

### วิธีทำงานร่วมกัน
1. `git pull` ก่อนเริ่มทุกครั้ง
2. แก้เฉพาะไฟล์ของวันที่ตัวเองรับผิดชอบ เพื่อไม่ให้ชนกัน
3. ไฟล์ใหญ่เกิน 50 MB อย่า commit ให้วางบน NAS แล้วใส่ path ไว้ใน README แทน
