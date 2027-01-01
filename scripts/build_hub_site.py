"""Generate PromptCraft TH static hub (static/index.html + 5 /k/<slug>/index.html pages).

Strictly uses relative paths so GitHub Pages subpath (/gemini-solopreneur-hub/) works cleanly.
"""

from __future__ import annotations

import html
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
STATIC_DIR = ROOT / "static"

FAVICON_LINK = (
    '<link rel="icon" type="image/svg+xml" href="data:image/svg+xml,%3Csvg xmlns=\'http://www.w3.org/2000/svg\' '
    'viewBox=\'0 0 32 32\'%3E%3Crect width=\'32\' height=\'32\' rx=\'7\' fill=\'%231F4D3A\'/%3E'
    '%3Ctext x=\'16\' y=\'21\' font-size=\'14\' font-family=\'monospace\' font-weight=\'700\' '
    'fill=\'%23ffffff\' text-anchor=\'middle\'%3EPC%3C/text%3E%3C/svg%3E">'
)

GOOGLE_FONTS_LINK = (
    FAVICON_LINK + '\n  '
    '<link rel="preconnect" href="https://fonts.googleapis.com">\n'
    '  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>\n'
    '  <link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@500;700&'
    'family=IBM+Plex+Sans+Thai:wght@400;500;600;700&display=swap" rel="stylesheet">'
)

FASTWORK_URL = "https://fastwork.com/th/user/jjqf3c?tab=services"

ZERO_HALLUCINATION_BLOCK = (
    "\n\nกติกาควบคุมคุณภาพ (บังคับ):\n"
    "1) ตอบเฉพาะข้อมูลที่ให้ไปด้านบนเท่านั้น\n"
    "2) ห้ามเดาราคา ค่าส่ง ส่วนลด เบอร์โทร LINE หรือสรรพคุณที่ไม่ได้ระบุ\n"
    "3) หากข้อมูลไม่พอหรือไม่แน่ใจข้อไหน ให้แยกหัวข้อ 'ข้อมูลที่ต้องถามร้านเพิ่ม' บอกตรงๆ อย่าเดา\n"
    "4) ห้ามขอหรือแสดงข้อมูลส่วนบุคคลจริง (PDPA) หากพบเบอร์โทร/เลขบัตรให้เตือนให้ซ่อนก่อน"
)

PACKS = [
    {
        "slug": "order",
        "code": "ORDER",
        "tag": "ขายดี · ประหยัดเวลาสุด",
        "title": "แปลงแชตทั้งวันเป็นตารางออเดอร์ & ข้อความทวงยอดสุภาพ",
        "summary": "วางแชตลูกค้าที่ลบเบอร์โทร/ที่อยู่แล้ว ให้ Gemini จัดตารางลูกค้า · สินค้า · จำนวน · ยอดเงิน · สถานะโอน และร่างข้อความทวงยอดแบบสุภาพ",
        "warning": "PDPA Safe: ลบชื่อจริง เบอร์โทร เลขบัตร และที่อยู่จัดส่งออกก่อนวางแชตลง Gemini เสมอ (หรือใช้ตัวซ่อนข้อมูลออฟไลน์ใน ORDER Pro Kit ด้านล่าง)",
        "fields": [
            {"id": "shop_name", "label": "ชื่อร้าน / ประเภทสินค้า", "type": "text", "default": "ร้านบ้านขนมโฮมเมด"},
            {"id": "tone", "label": "โทนข้อความทวงยอด", "type": "select", "default": "สุภาพ เป็นกันเอง ลงท้ายค่ะ/นะคะ", "options": [
                "สุภาพ เป็นกันเอง ลงท้ายค่ะ/นะคะ",
                "สุภาพ ทางการ ลงท้ายครับ",
                "กระชับ ตรงประเด็น ไม่กดดัน"
            ]},
            {"id": "pay_deadline", "label": "เวลาตัดรอบโอน", "type": "text", "default": "16:00 น. จัดส่งรอบวันถัดไป"},
            {"id": "chat_sample", "label": "วางแชตลูกค้า (ซ่อนเบอร์/ที่อยู่แล้ว)", "type": "textarea", "default": "[CUST-01]: เอาคุกกี้เนยสด 2 กล่อง กล่องละ 180 ค่ะ โอนแล้วนะคะ\n[CUST-02]: สั่งบราวนี่ 3 กล่อง กล่องละ 150 ยังไม่โอน เดี๋ยวเย็นนี้โอนให้ครับ"},
        ],
        "prompt": (
            "คนอ่าน/ผู้ใช้คือ เจ้าของร้าน \"{{shop_name}}\" ที่ต้องสรุปยอดออเดอร์ประจำวัน\n"
            "นำไปใช้ที่ ตาราง Excel/Google Sheets และตอบกลับลูกค้าทางแชต เพื่อไม่ให้ตกหล่นบิลและทวงยอดได้นุ่มนวล\n"
            "โทนข้อความทวงยอด: {{tone}} (รอบตัดโอน: {{pay_deadline}})\n"
            "รูปแบบคำตอบ:\n"
            "1) ตาราง Markdown คอลัมน์: รหัสลูกค้า | สินค้า | จำนวน | ยอดรวม (บาท) | สถานะโอน | หมายเหตุต้องตรวจ\n"
            "2) รายการ 'ข้อความทวงยอดสุภาพ' เฉพาะคนที่ยังไม่โอน (ไม่เกิน 3 บรรทัดต่อคน)\n"
            "3) แจ้งรายการข้อมูลไม่ครบที่เจ้าของร้านควรเช็กซ้ำเอง — ห้ามบวกเลขเองหากรายการซับซ้อน ให้ระบุว่าให้ตรวจยอดด้วยสูตร Excel อีกครั้ง\n\n"
            "ข้อความแชตวันนี้ (ลบข้อมูลส่วนตัวแล้ว):\n{{chat_sample}}"
            + ZERO_HALLUCINATION_BLOCK
        ),
        "steps": [
            "ลบชื่อจริง เบอร์โทร และที่อยู่ลูกค้าออกจากแชตก่อนวาง (PDPA)",
            "กดคัดลอกคำสั่งแล้วนำไปวางใน Gemini",
            "ตรวจสอบรายการยอดเงินและสถานะโอนเทียบกับสลิปจริงทุกครั้ง",
            "ย้ายข้อมูลเข้า Excel สูตรอัตโนมัติ (หรือใช้ ORDER Pro Kit ด้านล่างเพื่อคำนวณเลขเป๊ะ 100%)"
        ],
        "secondary_cta": None,
    },
    {
        "slug": "profit",
        "code": "PROFIT",
        "tag": "กันขาดทุนค่า GP",
        "title": "ตั้งราคาขาย 3 ระดับ & เช็กจุดคุ้มทุนหลังหักค่า GP แพลตฟอร์ม",
        "summary": "กรอกต้นทุนสินค้า ค่าแพ็ก ค่าส่ง และค่าธรรมเนียม Shopee / TikTok Shop ให้ Gemini ออกตารางราคา 3 ระดับพร้อมเตือนจุดขายขาดทุนแฝง",
        "warning": "เตือนสำคัญ: ค่าธรรมเนียม Shopee / TikTok Shop เปลี่ยนได้ตามหมวดสินค้าและโปรโมชัน โปรดเช็กตัวเลข % จากหน้า Seller Centre ล่าสุด และตรวจสูตรซ้ำใน Excel",
        "fields": [
            {"id": "product", "label": "ชื่อสินค้า & ขนาด", "type": "text", "default": "คุกกี้เนยสดกระปุก 250g"},
            {"id": "cogs", "label": "ต้นทุนสินค้าต่อชิ้น (บาท)", "type": "text", "default": "68"},
            {"id": "pack_ship", "label": "ค่าแพ็ก + กล่อง + ค่าส่งที่ร้านออกเอง (บาท)", "type": "text", "default": "18"},
            {"id": "channel_gp", "label": "ช่องทางและค่า GP รวม (%)", "type": "text", "default": "Shopee ประมาณ 11.5% / TikTok Shop ประมาณ 9.5%"},
            {"id": "target_margin", "label": "กำไรสุทธิขั้นต่ำที่ต้องการ (%)", "type": "text", "default": "30%"},
        ],
        "prompt": (
            "คนอ่าน/ผู้ใช้คือ เจ้าของร้านค้าออนไลน์ที่กำลังตั้งราคาสินค้า \"{{product}}\"\n"
            "นำไปใช้ที่ แผนตั้งราคาขายบน {{channel_gp}} เพื่อกันขายดีแต่ขาดทุนค่าธรรมเนียม\n"
            "ข้อมูลตั้งต้น:\n"
            "- ต้นทุนสินค้า: {{cogs}} บาท/ชิ้น\n"
            "- ค่าแพ็ก/กล่อง/ค่าส่งที่ร้านรับผิดชอบ: {{pack_ship}} บาท/ชิ้น\n"
            "- เป้าหมายกำไรสุทธิขั้นต่ำ: {{target_margin}}\n"
            "รูปแบบคำตอบ:\n"
            "1) ตารางเปรียบเทียบราคาขาย 3 ระดับ (ประหยัด / มาตรฐาน / พรีเมียมแบบจัดเซ็ต) แสดง: ราคาขาย | หัก GP | หักต้นทุนรวม | กำไรสุทธิ/ชิ้น | Margin%\n"
            "2) ข้อเสนอโปรโมชันส่งฟรีหรือคูปองส่วนลดสูงสุดที่ยังไม่ทำให้ขาดทุน (ไม่เกิน 3 ข้อ)\n"
            "3) แสดงวิธีคิดทุกบรรทัดเพื่อให้ฉันนำสูตรไปผูกตรวจสอบใน Excel ต่อได้"
            + ZERO_HALLUCINATION_BLOCK
        ),
        "steps": [
            "เช็กค่า GP และค่าธรรมเนียมชำระเงินล่าสุดจากหลังบ้านแพลตฟอร์ม",
            "วางคำสั่งลง Gemini เพื่อเทียบราคาทั้ง 3 ระดับ",
            "นำสูตรไปกรอกในตาราง Excel เพื่อล็อกตัวเลขคำนวณจริง (ห้ามใช้เลขที่ AI ประมาณล้วน)",
            "ทดสอบราคาจริง 7 วันและบันทึกกำไรต่อช่องทางแยกกัน"
        ],
        "secondary_cta": None,
    },
    {
        "slug": "staff",
        "code": "STAFF",
        "tag": "Google Gemini Gems",
        "title": "ตั้งทีมพนักงาน AI 4 ตำแหน่งใน Gemini Gems จากไฟล์ร้านใบเดียว",
        "summary": "สร้างคำสั่ง System Prompt แยก 4 บทบาท (แอดมินตอบแชต · แคปชัน · สรุปงาน · วางแผนโปร) ที่อ้างอิงเฉพาะข้อมูลจริงของร้าน ไม่มโนราคา",
        "warning": "เคล็ดลับแม่นยำ: ใช้ไฟล์เดียวชื่อ store_truth.md อัปโหลดเข้า Gemini Gems ทั้ง 4 ตัว หากเปลี่ยนราคาเมื่อไรให้อัปเดตไฟล์นั้นพร้อมกันทุก Gem",
        "fields": [
            {"id": "biz_type", "label": "ชื่อร้าน & ธุรกิจ", "type": "text", "default": "ร้านกาแฟและเบเกอรีละมุน"},
            {"id": "role", "label": "เลือกตำแหน่งพนักงาน AI ที่จะสร้าง", "type": "select", "default": "แอดมินตอบแชตลูกค้า", "options": [
                "แอดมินตอบแชตลูกค้า",
                "คนเขียนแคปชันขายของ 3 สไตล์",
                "คนสรุปข้อมูลออเดอร์รายวัน (ตรวจร่วมกับ Excel)",
                "คนวางแผนโปรโมชันสัปดาห์หน้า (คุมส่วนลด)"
            ]},
            {"id": "brand_voice", "label": "ตัวอย่างน้ำเสียงร้านที่ชอบ", "type": "text", "default": "สวัสดีค่ะ ขนมรอบใหม่พร้อมส่งทุกวัน 11 โมง สนใจกล่องไหนทักบอกได้เลยนะคะ"},
            {"id": "max_disc", "label": "เพดานส่วนลดสูงสุดที่ห้ามเกิน", "type": "text", "default": "15%"},
        ],
        "prompt": (
            "ช่วยเขียนคำสั่ง (System Instructions) สำหรับสร้าง Google Gemini Gem ตำแหน่ง \"{{role}}\" ให้ธุรกิจ \"{{biz_type}}\"\n"
            "เงื่อนไขการใช้งาน:\n"
            "- ยึดโทนตามตัวอย่างจริงนี้: \"{{brand_voice}}\"\n"
            "- ตอบสั้น กระชับ ไม่เกิน 3–5 บรรทัด เป็นข้อๆ อ่านง่ายบนมือถือ\n"
            "- เพดานส่วนลดสูงสุดที่เสนอได้: {{max_disc}}\n"
            "- อ้างอิงราคา สต็อก เวลาเปิดปิด และค่าส่งจากไฟล์ store_truth.md ที่แนบไว้เท่านั้น\n"
            "รูปแบบคำตอบที่ต้องการ:\n"
            "1) บล็อกคำสั่ง Gem Instructions พร้อมคัดลอกไปวาง\n"
            "2) รายการคำถามตัวอย่าง 3 ข้อเพื่อทดสอบว่า Gem ไม่มโนข้อมูลนอกไฟล์\n"
            "3) คำเตือนเฉพาะตำแหน่งนี้ (เช่น หากเป็นงานสรุปยอด ให้เตือนให้ยืนยันผลรวมด้วยสูตร Excel/Python เสมอ)"
            + ZERO_HALLUCINATION_BLOCK
        ),
        "steps": [
            "เตรียมไฟล์ข้อความ store_truth.md ใส่ราคา ค่าส่ง และเวลาเปิดปิดจริงให้ครบ",
            "เลือกตำแหน่งที่ต้องการแล้วคัดลอกคำสั่งไปวางในหน้าสร้าง Gemini Gem",
            "อัปโหลด store_truth.md แนบไว้เป็น Knowledge ของ Gem",
            "ทดลองถามเรื่องที่ไม่มีในไฟล์ เช่น 'ส่งต่างประเทศไหม' เพื่อเช็กว่า AI ตอบตรงๆ ว่าไม่รู้"
        ],
        "secondary_cta": None,
    },
    {
        "slug": "n8n",
        "code": "N8N",
        "tag": "Automation 24 ชม.",
        "title": "ออกแบบผังระบบอัตโนมัติ n8n + Gemini ลดงานซ้ำในร้านค้าออนไลน์",
        "summary": "บอกงานซ้ำที่กินเวลาทุกวัน ให้ Gemini แตกเป็นผัง Node ของ n8n พร้อมจุดเช็กข้อผิดพลาด และจุดที่ควรให้คนตรวจอนุมัติก่อนส่งออก",
        "warning": "ความปลอดภัย: ห้ามวาง API Key, Webhook Secret หรือรหัสผ่านจริงลงในแชต AI ใช้ชื่อตัวแปร Placeholder แทนเสมอ",
        "fields": [
            {"id": "pain_task", "label": "งานซ้ำที่อยากให้ทำอัตโนมัติ", "type": "text", "default": "รับออเดอร์จาก LINE/ฟอร์ม → บันทึกลง Google Sheets → ส่งสรุปยอดเข้า Telegram ทุก 20:00 น."},
            {"id": "apps", "label": "แอปที่ร้านใช้อยู่แล้ว", "type": "text", "default": "Google Sheets, Gmail, LINE OA, Telegram"},
            {"id": "volume", "label": "ปริมาณงานโดยประมาณต่อวัน", "type": "text", "default": "30–80 ออเดอร์/วัน"},
            {"id": "human_gate", "label": "จุดที่อยากให้คนตรวจเองก่อนเสมอ", "type": "text", "default": "ตรวจสลิปโอนเงินจริง และอนุมัติข้อความคืนเงิน"},
        ],
        "prompt": (
            "คนอ่าน/ผู้ใช้คือ เจ้าของร้านออนไลน์ที่อยากลดงานซ้ำโดยใช้ n8n + Google Gemini\n"
            "นำไปใช้ที่ ระบบหลังบ้านร้านค้าเพื่อออกแบบ Workflow ที่เสถียรและไม่เผา Token เกินจำเป็น\n"
            "ข้อมูลงาน:\n"
            "- งานซ้ำ: {{pain_task}}\n"
            "- แอปที่ใช้: {{apps}}\n"
            "- ปริมาณงาน: {{volume}}\n"
            "- จุดที่คนต้องตรวจเอง (Human Gate): {{human_gate}}\n"
            "รูปแบบคำตอบ:\n"
            "1) ตารางลำดับ Node ของ n8n: ลำดับ | ชื่อ Node | แอป/เครื่องมือ | ทำหน้าที่อะไร (ระบุชัดว่าจุดไหนใช้สูตร/โค้ดธรรมดา จุดไหนค่อยใช้ Gemini)\n"
            "2) วิธีกันพลาด 3 ข้อ (เช่น กันข้อมูลซ้ำ, แจ้งเตือนเมื่อ Node พัง, การสำรองไฟล์)\n"
            "3) งานชิ้นแรกที่ควรสร้างและทดสอบจบใน 30 นาที"
            + ZERO_HALLUCINATION_BLOCK
        ),
        "steps": [
            "เลือกงานซ้ำแค่ 1 เส้นทางที่กินเวลามากที่สุดก่อน",
            "ให้ Gemini ออกแบบตาราง Node โดยแยกงานคำนวณไปใช้ Code/Sheets แทน LLM",
            "ทดลองสร้างบน n8n ในเครื่องด้วยข้อมูลจำลองก่อนต่อของจริง",
            "ต้องการไฟล์ Excel/Sheets พร้อมใช้ก่อน? กดดูชุด ORDER Pro Kit ด้านล่าง หรือจ้างติดตั้งครบระบบผ่าน Fastwork"
        ],
        "secondary_cta": {
            "label": "จ้างติดตั้งระบบ n8n พร้อมใช้ให้ทั้งร้าน (Fastwork)",
            "url": FASTWORK_URL,
        },
    },
    {
        "slug": "hook",
        "code": "HOOK",
        "tag": "7 กฎไวรัล",
        "title": "ตรวจสคริปต์คลิปขายของ & สร้าง 10 พาดหัว Hook หยุดนิ้ว",
        "summary": "ใช้โครงสร้าง 7 กฎเช็กก่อนโพสต์ (ตัวเลขประโยคแรก · ล็อกข้อ 1 🔒 · ไม่แจกเต็มในแคปชัน) เพื่อเปลี่ยนคลิปธรรมดาให้คนหยุดดูและคอมเมนต์",
        "warning": "Anti-Shadowban: ห้ามวางลิงก์ภายนอกลงในแคปชันหลักของ TikTok / IG Reels / FB ให้ใช้คีย์เวิร์ดคอมเมนต์แล้วส่งลิงก์ในคอมเมนต์แรกที่ปักหมุดหรือ DM แทน",
        "fields": [
            {"id": "topic", "label": "หัวข้อคลิป / สินค้าที่จะนำเสนอ", "type": "text", "default": "ระบบรวมออเดอร์ 3 ช่องทางด้วย Gemini + Excel สูตรอัตโนมัติ"},
            {"id": "audience", "label": "คนดูเป้าหมายที่ใช้อะไรอยู่แล้ว", "type": "text", "default": "แม่ค้า Shopee/TikTok ที่ยังรวมออเดอร์ด้วยมือทุกคืน"},
            {"id": "keyword", "label": "คีย์เวิร์ดให้คนคอมเมนต์", "type": "text", "default": "ORDER"},
            {"id": "proof", "label": "หลักฐาน/ตัวเลขจริงที่ทดสอบมาแล้ว", "type": "text", "default": "ลดเวลารวมออเดอร์และเช็กค่า GP เหลือไม่ถึง 5 นาที"},
        ],
        "prompt": (
            "คนอ่าน/ผู้ใช้คือ ครีเอเตอร์/เจ้าของร้านที่จะโพสต์คลิปสั้นแนวตั้ง 35–45 วินาที หรืออัลบั้มภาพ 6 สไลด์\n"
            "เป้าหมายคือ ให้ \"{{audience}}\" หยุดดูใน 3 วินาทีแรก กด Save และคอมเมนต์คำว่า \"{{keyword}}\"\n"
            "ข้อมูลคลิป:\n"
            "- หัวข้อ: {{topic}}\n"
            "- หลักฐานจริง: {{proof}}\n"
            "กติกาบังคับ (7 กฎก่อนโพสต์):\n"
            "1) ประโยคแรกพูดตรงถึงปัญหาคนดูทันที ไม่แนะนำตัวช่อง\n"
            "2) ต้องมีตัวเลขในประโยคแรก\n"
            "3) พาดหัวเฟรมแรก 1–2 บรรทัดต้องตรงกับเสียงพูดเป๊ะ และเสนอจุด 'ล็อกข้อ 1 (🔒)' ให้คนดูจบ\n"
            "4) บอกของแจกฟรีภายในวินาทีที่ 4–13\n"
            "5) ทุกข้อใช้สูตร: ชื่อ → ทำอะไรได้ → หลักฐานจริง 1 ประโยค\n"
            "6) ข้อจำกัดพูดสั้นแค่ 1 ประโยค\n"
            "7) ห้ามวาง Prompt เต็มลงแคปชัน ปิดด้วยคีย์เวิร์ด {{keyword}}\n"
            "รูปแบบคำตอบ: 10 พาดหัว Hook หลากหลายมุม + โครงบทคลิป 45 วินาที + แคปชันสั้น 3 บรรทัด + แฮชแท็ก 4 คำ"
            + ZERO_HALLUCINATION_BLOCK
        ),
        "steps": [
            "เลือก Hook ที่มีตัวเลขและตรงปัญหาจริงที่สุด 1 อัน",
            "วางผังระบบเต็มใบหรือหน้าจอไฟล์จริงตั้งแต่เฟรมแรก (0:00)",
            "ล็อกข้อที่คุ้มที่สุดไว้เป็น 🔒 จนถึงวินาทีท้ายคลิปเพื่อดึง Retention",
            "โพสต์พร้อมปักหมุดคอมเมนต์แรกลิงก์ไปที่หน้า /k/<keyword> ของคุณ"
        ],
        "secondary_cta": None,
    },
]


def render_header(root_prefix: str, active_slug: str = "") -> str:
    links = [
        ("หน้าหลัก", root_prefix, active_slug == ""),
        ("ORDER", f"{root_prefix}k/order/", active_slug == "order"),
        ("PROFIT", f"{root_prefix}k/profit/", active_slug == "profit"),
        ("STAFF", f"{root_prefix}k/staff/", active_slug == "staff"),
        ("N8N", f"{root_prefix}k/n8n/", active_slug == "n8n"),
        ("HOOK", f"{root_prefix}k/hook/", active_slug == "hook"),
    ]
    nav_html = "\n        ".join(
        f'<a class="nav-pill{" active" if is_act else ""}" href="{href}">{label}</a>'
        for label, href, is_act in links
    )
    return f"""<header class="site-header">
  <div class="container header-inner">
    <a class="brand" href="{root_prefix}">
      <span class="brand-mark">PC</span>
      <span>PromptCraft TH</span>
      <span class="brand-sub">ระบบร้านค้าคนเดียวด้วย Gemini</span>
    </a>
    <nav class="nav-links" aria-label="หมวดคีย์เวิร์ด">
      {nav_html}
    </nav>
  </div>
</header>"""


def render_footer(root_prefix: str) -> str:
    return f"""<footer class="site-footer">
  <div class="container footer-inner">
    <span>PromptCraft TH — คลังเครื่องมือ Gemini ฟรี + ชุดไฟล์พร้อมใช้สำหรับร้านค้าและ Solopreneur ไทย</span>
    <span><a href="{root_prefix}">กลับหน้าหลัก</a> · <a href="{FASTWORK_URL}" target="_blank" rel="noopener noreferrer">บริการติดตั้งระบบ (Fastwork)</a></span>
  </div>
</footer>"""


def render_upsell_modal() -> str:
    return """<div id="product-preview-modal" class="modal-backdrop" hidden role="dialog" aria-modal="true" aria-labelledby="modal-prod-title">
  <div class="modal-card">
    <h3 id="modal-prod-title">ORDER Pro Kit v1.0</h3>
    <p id="modal-prod-summary">ชุดไฟล์พร้อมใช้ประกอบด้วย Excel สูตรอัตโนมัติ, เครื่องมือ PDPA ออฟไลน์, 4 Gemini Gems และคู่มือ PDF</p>
    <p><strong>วิธีรับไฟล์ทันที:</strong> เมื่อตั้งค่าลิงก์ Gumroad ใน <code>products_config.js</code> ปุ่มนี้จะเปิดหน้าตัดบัตรและดาวน์โหลดอัตโนมัติ 24 ชม. ทันที</p>
    <div class="modal-actions">
      <a id="modal-fastwork-link" class="btn btn-accent" href="https://fastwork.com/th/user/jjqf3c?tab=services" target="_blank" rel="noopener noreferrer">ทักรับไฟล์ / จ้างปรับเฉพาะร้านที่ Fastwork</a>
      <button id="btn-close-modal" type="button" class="btn btn-ghost">ปิดหน้าต่าง</button>
    </div>
  </div>
</div>"""


def render_upsell_box(secondary_cta: dict | None = None) -> str:
    sec_html = ""
    if secondary_cta:
        sec_html = (
            f'<a class="upsell-secondary" href="{html.escape(secondary_cta["url"])}" '
            f'target="_blank" rel="noopener noreferrer">{html.escape(secondary_cta["label"])}</a>'
        )
    return f"""<section class="upsell-box reveal reveal-d3" aria-label="ชุดไฟล์สำเร็จรูปพร้อมใช้">
  <div class="upsell-layout">
    <div>
      <span class="upsell-badge">ทางลัด · ซื้อครั้งเดียวใช้ตลอดไป</span>
      <h2>ขี้เกียจประกอบสูตรเอง? โหลดชุด ORDER Pro Kit v1.0 พร้อมใช้ทันที</h2>
      <p class="upsell-sub">หยุดเสียเวลาก๊อปวางหรือบวกเลขผิดในแชต AI — ใช้ไฟล์ Excel สูตรจริงคู่กับตัวซ่อนข้อมูล PDPA ออฟไลน์ได้ใน 5 นาที</p>
      <ul class="upsell-list">
        <li><strong>Excel รวมออเดอร์ 4 ชีต สูตรอัตโนมัติ 100%:</strong> แยกช่องทาง Shopee / TikTok / LINE / FB, คำนวณค่า GP และสร้างข้อความทวงยอดสุภาพให้อัตโนมัติ</li>
        <li><strong>เว็บแอปออฟไลน์ซ่อน PDPA ไฟล์เดียว:</strong> ปิดบังเบอร์โทร/เลขบัตร/ที่อยู่ลูกค้าก่อนส่งเข้า Gemini แล้วแปลงผลกลับเป็น CSV เปิด Excel ได้ทันที</li>
        <li><strong>คู่มือ 4 พนักงาน AI (Gemini Gems):</strong> พร้อมแม่แบบไฟล์ความจริงร้าน <code>store_truth_template.md</code></li>
        <li><strong>QuickStart Guide (PDF ภาษาไทย):</strong> อ่านจบพร้อมเปิดใช้จริงใน 5 นาที</li>
      </ul>
    </div>
    <div class="upsell-cta-panel">
      <div class="price-row">
        <span class="price-main">$12</span>
        <span class="price-thb">(~฿390)</span>
      </div>
      <div class="price-note">จ่ายครั้งเดียว · ไม่มีรายเดือน · ส่งไฟล์อัตโนมัติ</div>
      <button type="button" class="btn btn-accent" data-product-buy="order_pack_v1">ดาวน์โหลด ORDER Pro Kit</button>
      {sec_html}
    </div>
  </div>
</section>"""


def render_home() -> str:
    cards = []
    for p in PACKS:
        cards.append(
            f"""<a class="pack-card" href="./k/{p['slug']}/">
        <div class="pack-top">
          <span class="pack-code">{html.escape(p['code'])}</span>
          <span class="pack-tag">{html.escape(p['tag'])}</span>
        </div>
        <h3>{html.escape(p['title'])}</h3>
        <p>{html.escape(p['summary'])}</p>
        <span class="pack-foot">เปิดเครื่องมือกรอกคำสั่งฟรี →</span>
      </a>"""
        )
    quick_chips = "\n              ".join(
        f'<a class="code-chip" href="./k/{p["slug"]}/">{p["code"]}</a>' for p in PACKS
    )
    return f"""<!DOCTYPE html>
<html lang="th">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>PromptCraft TH — คลังคำสั่ง Gemini ฟรี & ชุดไฟล์พร้อมใช้สำหรับร้านค้า</title>
  <meta name="description" content="พิมพ์รหัสจากคลิปเพื่อรับเครื่องมือประกอบคำสั่ง Gemini แบบเติมคำฟรี พร้อมชุดไฟล์ Excel สูตรจริงและเครื่องมือ PDPA ออฟไลน์">
  {GOOGLE_FONTS_LINK}
  <link rel="stylesheet" href="./assets/styles.css">
</head>
<body>
  {render_header("./", "")}
  <main class="container">
    <section class="hero reveal">
      <div class="hero-layout">
        <div>
          <span class="kicker-chip"><span class="kicker-dot"></span>GEMINI SOLOPRENEUR HUB · ฟรีไม่ต้องล็อกอิน</span>
          <h1>เปลี่ยนแชตและงานซ้ำร้านค้า ให้จบด้วย Gemini และไฟล์สูตรจริง</h1>
          <p class="hero-lead">เลือกหมวดหรือพิมพ์รหัสที่เห็นในคลิป เพื่อกรอกข้อมูลร้านของคุณและคัดลอกคำสั่ง Gemini ที่กันอาการมโนราคา/ข้อมูลผิดได้ทันที — หรือข้ามไปโหลดชุดไฟล์ Excel สำเร็จรูปพร้อมใช้ได้เลย</p>
        </div>
        <div class="lookup-panel reveal reveal-d1">
          <form id="keyword-lookup-form" data-root-prefix="./">
            <label class="lookup-label" for="keyword-input">พิมพ์รหัสจากคลิป (เช่น ORDER, PROFIT, STAFF)</label>
            <div class="lookup-row">
              <input id="keyword-input" class="lookup-input" type="text" placeholder="ORDER" autocomplete="off">
              <button type="submit" class="btn btn-accent">เปิดชุดคำสั่ง</button>
            </div>
            <div class="lookup-quick">
              <span>รหัสพร้อมใช้:</span>
              {quick_chips}
            </div>
            <p id="keyword-feedback" class="lookup-feedback" aria-live="polite"></p>
          </form>
        </div>
      </div>
    </section>

    <section class="section reveal reveal-d2">
      <div class="section-head">
        <h2 class="section-title">คลังเครื่องมือสร้างคำสั่ง Gemini ฟรี (5 ชุดหลัก)</h2>
        <p class="section-note">ฝัง 5 กฎ Zero-Hallucination และคำเตือน PDPA ในทุกชุด</p>
      </div>
      <div class="pack-grid">
        {"".join(cards)}
      </div>
    </section>

    <section class="section">
      <div class="section-head">
        <h2 class="section-title">หลักการออกแบบที่ทำให้ระบบนี้ต่างจากแชต AI ทั่วไป</h2>
      </div>
      <div class="truth-grid">
        <div class="truth-card">
          <strong>1. ห้ามให้ AI บวกเลขแทนสูตรจริง</strong>
          <span>ใช้ Gemini สรุปข้อความและร่างแชต แต่แยกงานรวมยอด/ค่า GP/กำไรสุทธิให้ Excel หรือ Python คำนวณ 100%</span>
        </div>
        <div class="truth-card">
          <strong>2. เกราะกันข้อมูลลูกค้าหลุด (PDPA)</strong>
          <span>ลบชื่อจริง เบอร์โทร เลขบัตร และที่อยู่ก่อนส่งแชตให้ AI ทุกครั้งด้วยตัวซ่อนออฟไลน์ในเบราว์เซอร์</span>
        </div>
        <div class="truth-card">
          <strong>3. Zero-Hallucination ฝังในทุกคำสั่ง</strong>
          <span>บังคับ AI ตอบเฉพาะข้อมูลที่มีในไฟล์ร้าน หากไม่รู้ให้ถามเพิ่มแทนการแต่งราคาหรือเงื่อนไขส่งของเอง</span>
        </div>
        <div class="truth-card">
          <strong>4. ไม่ผูกค่าเช่ารายเดือนเพิ่ม</strong>
          <span>รันได้บนบัญชี Google Gemini ที่ใช้งานอยู่แล้ว คู่กับไฟล์ Excel และ Google Sheets มาตรฐาน</span>
        </div>
      </div>
    </section>

    {render_upsell_box(None)}
  </main>
  {render_footer("./")}
  {render_upsell_modal()}
  <script src="./assets/products_config.js"></script>
  <script src="./assets/app.js"></script>
</body>
</html>
"""


def render_pack_page(pack: dict) -> str:
    root_prefix = "../../"
    field_htmls = []
    for f in pack["fields"]:
        fid = f["id"]
        lbl = html.escape(f["label"])
        dval = html.escape(f["default"])
        if f["type"] == "select":
            opts = "\n".join(
                f'<option value="{html.escape(o)}"{" selected" if o == f["default"] else ""}>{html.escape(o)}</option>'
                for o in f["options"]
            )
            field_htmls.append(
                f'<div class="field"><label for="f-{fid}">{lbl}</label>'
                f'<select id="f-{fid}" data-var="{fid}" data-default="{dval}">{opts}</select></div>'
            )
        elif f["type"] == "textarea":
            field_htmls.append(
                f'<div class="field"><label for="f-{fid}">{lbl}</label>'
                f'<textarea id="f-{fid}" data-var="{fid}" data-default="{dval}">{dval}</textarea></div>'
            )
        else:
            field_htmls.append(
                f'<div class="field"><label for="f-{fid}">{lbl}</label>'
                f'<input id="f-{fid}" type="text" data-var="{fid}" data-default="{dval}" value="{dval}"></div>'
            )

    steps_html = "\n          ".join(
        f'<li class="check-item"><label><input type="checkbox" data-step="s{i+1}"><span>{html.escape(st)}</span></label></li>'
        for i, st in enumerate(pack["steps"])
    )

    json_template = json.dumps(pack["prompt"], ensure_ascii=False).replace("</", r"<\/")
    return f"""<!DOCTYPE html>
<html lang="th">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>{html.escape(pack['code'])} — {html.escape(pack['title'])} | PromptCraft TH</title>
  <meta name="description" content="{html.escape(pack['summary'])}">
  {GOOGLE_FONTS_LINK}
  <link rel="stylesheet" href="{root_prefix}assets/styles.css">
</head>
<body>
  {render_header(root_prefix, pack["slug"])}
  <main class="container">
    <section class="page-hero reveal">
      <a class="breadcrumb" href="{root_prefix}">← กลับคลังรหัสทั้งหมด</a>
      <div>
        <span class="kicker-chip"><span class="kicker-dot"></span>รหัส: {html.escape(pack['code'])} · {html.escape(pack['tag'])}</span>
        <h1>{html.escape(pack['title'])}</h1>
        <p class="hero-lead">{html.escape(pack['summary'])}</p>
      </div>
    </section>

    <section class="builder-grid reveal reveal-d1">
      <div class="card">
        <h2>1. กรอกข้อมูลร้านของคุณ</h2>
        <p class="card-sub">คำสั่งฝั่งขวาจะอัปเดตสดทันทีที่พิมพ์ (ข้อมูลไม่ถูกส่งออกไปไหน รันในเบราว์เซอร์ของคุณ 100%)</p>
        {"".join(field_htmls)}
        <div class="notice-strip">{html.escape(pack['warning'])}</div>
      </div>

      <div class="terminal-card">
        <div class="terminal-head">
          <span class="terminal-title">GEMINI PROMPT · /k/{html.escape(pack['slug'])}</span>
          <span class="terminal-badge">Zero-Hallucination ON</span>
        </div>
        <script type="application/json" id="prompt-template">{json_template}</script>
        <pre id="prompt-output" class="prompt-output"></pre>
        <div class="prompt-actions">
          <button id="btn-copy-prompt" type="button" class="btn btn-accent">คัดลอกคำสั่ง Gemini</button>
          <a class="btn btn-ghost" href="https://gemini.google.com/app" target="_blank" rel="noopener noreferrer">เปิด Google Gemini ↗</a>
        </div>
        <p class="terminal-note">ไม่ต้องล็อกอินเว็บนี้ · คัดลอกไปวางในแชต Google Gemini หรือ Gemini Gems ได้ทันที</p>
      </div>
    </section>

    <section class="card checklist-card reveal reveal-d2">
      <div class="progress-head">
        <h2>2. เช็กลิสต์ใช้งานจริง (บันทึกอัตโนมัติในเครื่องนี้)</h2>
        <span id="checklist-count" class="progress-count">ทำไปแล้ว 0 จาก {len(pack['steps'])} ขั้น</span>
      </div>
      <div class="progress-track"><div id="checklist-fill" class="progress-fill"></div></div>
      <ul class="check-list" data-checklist-key="{html.escape(pack['slug'])}">
        {steps_html}
      </ul>
    </section>

    {render_upsell_box(pack.get("secondary_cta"))}
  </main>
  {render_footer(root_prefix)}
  {render_upsell_modal()}
  <script src="{root_prefix}assets/products_config.js"></script>
  <script src="{root_prefix}assets/app.js"></script>
</body>
</html>
"""


def build_site() -> list[Path]:
    written: list[Path] = []
    home_path = STATIC_DIR / "index.html"
    home_path.parent.mkdir(parents=True, exist_ok=True)
    home_path.write_text(render_home(), encoding="utf-8")
    written.append(home_path)

    for pack in PACKS:
        out = STATIC_DIR / "k" / pack["slug"] / "index.html"
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(render_pack_page(pack), encoding="utf-8")
        written.append(out)
    return written


if __name__ == "__main__":
    paths = build_site()
    print(f"Built {len(paths)} static hub pages:")
    for p in paths:
        print(" -", p.relative_to(ROOT))
