"""Shared cells for the "AI vs เขียนเอง" lab (Days 2–4): same structure every day, day-specific task.

add_ai_lab(cells, ...) writes, in order:
  header · 1 task card · 2 data-safety rules · setup · 3 prompt helper · 4 hand-written · 5 paste AI code
  (+ trainer-only illustrative AI answer) · 6 automatic check · 7 comparison table + discussion · trainer note.

`cells` adapts the day's builder: md / code (everyone), ex (exercise with «answer» markers),
tmd / tcode (trainer copy only) and note (trainer note).
"""
import re
import textwrap

ANSWER = re.compile(r"«(.*?)»")


def trainer_note(text):
    """Same look as the Day 2 trainer notes."""
    body = textwrap.dedent(text).strip("\n").splitlines()
    return "> 🧑‍🏫 **หมายเหตุผู้สอน**\n>\n" + "\n".join("> " + line for line in body)


class TrainerOnly:
    """Adapter for a builder that makes one trainer notebook (Days 3–4): exercises are shown filled in."""

    def __init__(self, nb):
        self.nb = nb

    def md(self, text):
        self.nb.md(text)

    def code(self, text):
        self.nb.code(text)

    def ex(self, text):
        self.nb.code(ANSWER.sub(r"\1", textwrap.dedent(text)))
        self.nb.nb.cells[-1].metadata["tags"] = ["exercise"]

    tmd, tcode = md, code

    def note(self, text):
        self.nb.md(trainer_note(text))


SAFETY = """
### 2 · 🔒 กติกาความปลอดภัยข้อมูล (สำคัญที่สุดของแล็บนี้)
| ❌ ห้ามวางในแชต AI สาธารณะ | ✅ วางได้ |
|---|---|
| แถวข้อมูลสำรวจจริง (`df.head()`, ตารางที่คัดลอกจาก Excel){extra_no} | ชื่อคอลัมน์ (`list(df.columns)` หรือเฉพาะคอลัมน์ที่ใช้) |
| ไฟล์ Excel หรือภาพแบบสอบถามจริง | ความหมายของคอลัมน์และกติกาของข้อมูล |
| ข้อความ error ที่มีค่าจากข้อมูลจริงติดมา (ลบค่านั้นก่อน) | ข้อมูลตัวอย่างสมมติ (Handout A หรือที่แต่งขึ้นเอง) |

**ทำไม:** ข้อมูลสำรวจเป็นของลูกค้าและหน่วยงาน · มีชื่อและเบอร์โทรของผู้ติดต่อ (ข้อมูลส่วนบุคคลตาม PDPA) · บริการ AI บางเจ้าเก็บข้อความที่เราพิมพ์ไว้ และอาจนำไปใช้ฝึกโมเดล
AI ไม่ต้องเห็นข้อมูลจริงก็เขียนโค้ดได้ ขอแค่รู้ **ชื่อคอลัมน์และกติกาของข้อมูล** ซึ่ง cell ข้อ 3 เตรียมให้แล้ว
"""

PASTE = """
# 🤖 วางโค้ดจาก AI ใต้บรรทัดนี้ แล้วกด Shift+Enter
# - ลบบรรทัดที่อ่านไฟล์ใหม่ (pd.read_excel / pd.read_csv) หรือสร้างข้อมูลตัวอย่าง เพราะ df มีอยู่แล้ว
# - คำตอบสุดท้ายต้องอยู่ในตัวแปรชื่อ result (ถ้า AI ใช้ชื่ออื่น เพิ่มบรรทัด  result = ชื่อนั้น)
# - เจอ error: คัดลอกบรรทัดสุดท้ายกลับไปถาม AI ได้ (ตรวจก่อนว่าไม่มีค่าจากข้อมูลจริงติดไป)

"""

COMPARE = """
### 7 · เปรียบเทียบ (ดับเบิลคลิกที่ตารางนี้เพื่อพิมพ์ แล้วกด Shift+Enter)
| | ✍️ เขียนเอง | 🤖 AI |
|---|---|---|
| เวลาที่ใช้ (นาที) | | |
| ถูกต้องไหม (✅ / ❌ ต่างกันกี่รายการ) | | |
| ต้องแก้อะไรบ้างกว่าจะถูก | | |
| เข้าใจโค้ดทุกบรรทัดไหม | | |

**คุยกันในกลุ่ม**
{questions}
"""


def add_ai_lab(cells, *, heading, task, shape, setup, prompt, hand, hand_intro, ai_example, ai_intro,
               check, questions, note, extra_no="", after_check=None):
    c = cells
    c.md(f"""
{heading}
โจทย์เดียว ทำ 2 วิธี: ✍️ **เขียนเอง** ด้วยสิ่งที่เรียนมาแล้ว และ 🤖 **ถาม AI แชตสาธารณะ** (ChatGPT, Gemini, Claude หรือตัวที่ใช้อยู่) แล้วเทียบทั้งสองคำตอบกับคำตอบที่เชื่อถือได้

**บทเรียนของแล็บ:** AI เร็ว แต่ต้องตรวจ · คนที่รู้กฎและรู้จักข้อมูลคือคนที่จับข้อผิดพลาดของ AI ได้

| ขั้น | นาที |
|---|---|
| 1–3 · อ่านโจทย์ กติกาความปลอดภัย สร้าง prompt | 5 |
| 4 · ✍️ เขียนเอง | 10 |
| 5 · 🤖 ถาม AI แล้ววางโค้ด | 10 |
| 6 · ตรวจคำตอบอัตโนมัติ | 5 |
| 7 · เปรียบเทียบและคุยกัน | 5 |

### 1 · โจทย์
> **{task}**

**หน้าตาคำตอบที่ต้องได้:** {shape}
""")
    c.md(SAFETY.format(extra_no=extra_no))
    c.md("**เตรียมแล็บ** · รัน cell นี้ก่อน")
    c.code(setup)
    c.md("""
### 3 · ตัวช่วยเขียน prompt
cell นี้พิมพ์ข้อความภาษาไทยที่มี **โจทย์ · ชื่อคอลัมน์ · สิ่งที่ AI ไม่มีทางรู้เองเกี่ยวกับข้อมูลนี้** (ไม่มีแถวข้อมูลจริง)
คัดลอกข้อความระหว่างเส้นทั้งหมด ไปวางในแชต AI · จับเวลาตั้งแต่วาง prompt จนได้คำตอบที่รันผ่าน
""")
    c.code(prompt)
    c.md(f"""
### 4 · ✍️ เขียนเอง (จับเวลา)
{hand_intro}
""")
    c.ex(hand)
    c.md("""
### 5 · 🤖 วางโค้ดจาก AI (จับเวลา)
1. วาง prompt จากข้อ 3 ในแชต AI แล้วคัดลอก **โค้ด** ที่ได้
2. วางใน cell ด้านล่าง กด Shift+Enter · ถ้า error ลองแก้เอง หรือถาม AI ต่อ (นับเวลารวมด้วย)
3. อ่านโค้ดของ AI ทีละบรรทัด: ตรงกับที่ตัวเองเขียนไหม ต่างตรงไหน
""")
    c.code(PASTE)
    c.tmd(f"""
> 🧑‍🏫 **ตัวอย่างคำตอบแบบที่ AI มักให้** (สำหรับสาธิตเมื่อไม่มีอินเทอร์เน็ต · เป็นตัวอย่างประกอบการสอน ไม่ได้มาจาก AI ตัวใดตัวหนึ่ง)
> {ai_intro}
""")
    c.tcode(ai_example)
    c.md("""
### 6 · ตรวจคำตอบอัตโนมัติ
เทียบทั้งสองคำตอบกับ **คำตอบที่เชื่อถือได้** (กฎที่ตรวจแล้วใน `qc_pipeline.py` หรือค่าบนกระดาษจริง) · ✅ = ตรงกัน · ❌ = ต่างกัน พร้อมตัวอย่างที่ต่าง
""")
    c.code(check)
    if after_check:
        c.md(after_check)
    c.md(COMPARE.format(questions=textwrap.dedent(questions).strip("\n")))
    c.note(note)
