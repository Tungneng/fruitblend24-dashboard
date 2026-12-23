import html
import io
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from slave_bot import render_slave_chatbot_page

BRAND_NAME = "FruitBlend24"
BRAND_MONOGRAM = "FB24"
PREPARED_BY = "Nitipoom Udomsri"
AUTHOR_ROLE = "Business/Data Analyst"
CLIENT_NAME = "Atmind Group"

BRAND_PRIMARY_LIGHT = "#144D3A"
BRAND_PRIMARY_DARK = "#43B98C"
BRAND_GOLD_LIGHT = "#9C7B3C"
BRAND_GOLD_DARK = "#D8B675"

st.set_page_config(
    page_title=f"{BRAND_NAME} — Executive Analytics",
    layout="wide",
    initial_sidebar_state="expanded",
)

THEMES = {
    "light": {
        "bg": "#F5F6F3",
        "surface": "#FFFFFF",
        "surface_alt": "#EBEEE8",
        "sidebar_bg": "#ECEEE9",
        "border": "#D6DBD1",
        "border_strong": "#BCC4B5",
        "text": "#151F1A",
        "text_muted": "#4B5750",
        "text_subtle": "#616E66",
        "primary": BRAND_PRIMARY_LIGHT,
        "primary_soft": "rgba(20, 77, 58, 0.10)",
        "primary_mid": "#2A6F56",
        "primary_tint": "#4E8D74",
        "gold": BRAND_GOLD_LIGHT,
        "gold_soft": "rgba(156, 123, 60, 0.12)",
        "neg": "#A83E3E",
        "neg_soft": "rgba(168, 62, 62, 0.10)",
        "slate": "#7A847E",
        "slate_light": "#B7BEB8",
        "grid": "rgba(21, 31, 26, 0.08)",
        "hover_bg": "#FFFFFF",
        "hm_mid": "#F3F4F1",
        "hm_neg": "#B24343",
        "hm_pos": "#144D3A",
        "hm_text_dark": "#151F1A",
        "hm_text_light": "#FFFFFF",
        "badge_bg": "#E7ECE8",
        "tab_hover": "rgba(20, 77, 58, 0.06)",
    },
    "dark": {
        "bg": "#0C120F",
        "surface": "#131C18",
        "surface_alt": "#1D2A24",
        "sidebar_bg": "#0F1713",
        "border": "#26362E",
        "border_strong": "#3B5246",
        "text": "#EEF3F0",
        "text_muted": "#B8C6BE",
        "text_subtle": "#8EA096",
        "primary": BRAND_PRIMARY_DARK,
        "primary_soft": "rgba(67, 185, 140, 0.16)",
        "primary_mid": "#2D8A67",
        "primary_tint": "#69BC9C",
        "gold": BRAND_GOLD_DARK,
        "gold_soft": "rgba(216, 182, 117, 0.16)",
        "neg": "#E3746E",
        "neg_soft": "rgba(227, 116, 110, 0.16)",
        "slate": "#8A9991",
        "slate_light": "#4F6258",
        "grid": "rgba(238, 243, 240, 0.09)",
        "hover_bg": "#18241E",
        "hm_mid": "#1D2823",
        "hm_neg": "#B84C47",
        "hm_pos": "#2E8A66",
        "hm_text_dark": "#EEF3F0",
        "hm_text_light": "#FFFFFF",
        "badge_bg": "#1D2923",
        "tab_hover": "rgba(67, 185, 140, 0.10)",
    },
}

SKU_LABELS = {
    "th": {
        "Watermelon": "แตงโม (Watermelon)",
        "Pineapple": "สับปะรด (Pineapple)",
        "Guava": "ฝรั่ง (Guava)",
        "PassionFruit": "เสาวรส (PassionFruit)",
        "MixedBerryPremium": "มิกซ์เบอร์รี่ (MixedBerry)",
    },
    "en": {
        "Watermelon": "Watermelon",
        "Pineapple": "Pineapple",
        "Guava": "Guava",
        "PassionFruit": "Passion Fruit",
        "MixedBerryPremium": "Mixed Berry Premium",
    },
}

SKU_SHORT = {
    "Watermelon": "Watermelon",
    "Pineapple": "Pineapple",
    "Guava": "Guava",
    "PassionFruit": "Passion Fruit",
    "MixedBerryPremium": "Mixed Berry",
}

BRANCH_LABELS = {
    "Pattaya_Central": "Pattaya Central",
    "Pattaya_Beach": "Pattaya Beach",
    "BKK_Sukhumvit": "BKK Sukhumvit",
    "BKK_Ladprao": "BKK Ladprao",
}

PROMO_LABELS = {
    "th": {
        "RC000": "RC000 · ราคาปกติ (0%)",
        "RC101": "RC101 · Bundle (15%)",
        "RC102": "RC102 · Double Day (20%)",
        "RC103": "RC103 · Seasonal (12%)",
    },
    "en": {
        "RC000": "RC000 · Standard (0%)",
        "RC101": "RC101 · Bundle (15%)",
        "RC102": "RC102 · Double Day (20%)",
        "RC103": "RC103 · Seasonal (12%)",
    },
}

T = {
    "th": {
        "brand_sub": f"รายงานวิเคราะห์เชิงบริหาร · {CLIENT_NAME}",
        "period": "ก.ย. 2025 – ส.ค. 2026  ·  พยากรณ์ ก.ย. – พ.ย. 2026",
        "nav_hdr": "เมนูหลัก",
        "pref_hdr": "การแสดงผล",
        "lang_label": "ภาษา",
        "theme_label": "ธีมสี",
        "light_opt": "สว่าง",
        "dark_opt": "มืด",
        "meta_prepared": "จัดทำโดย",
        "meta_source": "ไฟล์ข้อมูล",
        "nav": [
            "01  สรุปผู้บริหาร",
            "02  ผลการดำเนินงานการเงิน",
            "03  สาขาและพอร์ตสินค้า",
            "04  ดีมานด์ ราคา และโปรโมชัน",
            "05  พยากรณ์ 3 เดือน และจำลองแผน",
            "06  ความถูกต้องข้อมูลและข้อจำกัด",
            "07  SLAVE (ทาส) · ผู้ช่วยถามตอบ",
        ],
        "p1_eye": "EXECUTIVE SUMMARY",
        "p1_title": "ภาพรวมธุรกิจและแผนพลิกกำไรใน 90 วัน",
        "p1_sub": "ผลประกอบการ 12 เดือนขาดทุนจากการดำเนินงาน -403K บาท แต่แผน B สามารถพลิกกลับเป็นกำไร +141K บาทในไตรมาสถัดไป (+853K เทียบ Baseline)",
        "p1_k1_lbl": "รายได้รวม 12 เดือน (THB)",
        "p1_k1_sub": "ต่ำกว่างบ 32.40M อยู่ -3.9%",
        "p1_k2_lbl": "กำไรขั้นต้น / GP Margin",
        "p1_k2_sub": "ต่ำกว่างบ 8.40M อยู่ -9.1%",
        "p1_k3_lbl": "กำไรจากการดำเนินงาน 12 เดือน",
        "p1_k3_sub": "มีกำไรเพียง 4 จาก 12 เดือน",
        "p1_k4_lbl": "คาดการณ์ OP แผน B (3 เดือน)",
        "p1_k4_sub": "ดีขึ้น +852,810 เทียบ Baseline",
        "p1_c1_t": "รายได้รายเดือนเทียบงบประมาณคงที่ (2.70M / เดือน)",
        "p1_c1_s": "ยอดหน้าร้อนสูงกว่าหน้าฝน 2.1 เท่า ผ่านงบเฉพาะ มี.ค.–พ.ค.",
        "p1_c2_t": "เส้นทางพลิกกำไร 3 เดือน (ก.ย.–พ.ย. 2026)",
        "p1_c2_s": "จาก Baseline สู่ Plan A และ Plan B (บาท)",
        "wf_base": "Baseline<br>(4 สาขา)",
        "wf_a": "ผล Plan A<br>(ราคา/โปร/ของเสีย)",
        "wf_b": "ผลรวมครัว<br>(ปิดลาดพร้าว)",
        "wf_final": "Plan B<br>(3 สาขา)",
        "rev_lbl": "รายได้จริง",
        "bud_lbl": "งบคงที่ (2.70M)",
        "findings_hdr": "5 ข้อค้นพบหลักสำหรับผู้บริหาร",
        "findings": [
            ("01", "งบประมาณไม่สะท้อนฤดูกาล", "รายได้จริงแกว่งจาก 1.91M (ก.ย.) ถึง 4.03M (เม.ย.) หรือ 2.11 เท่า แต่งบตั้งไว้คงที่ 2.70M ทุกเดือน ทำให้ประเมินผลงานผิดเพี้ยน"),
            ("02", "กำไรครึ่งปีหลังหดตัวจากต้นทุนผลไม้", "GP% ร่วงจาก 26.5% (ก.ย.–ต.ค.) เหลือ 19.8% (มิ.ย.–ส.ค.) เพราะเสาวรสต้นทุนพุ่ง +48.4% และมิกซ์เบอร์รี่ไต่ถึง 54.01 บาท/แก้ว"),
            ("03", "MixedBerryPremium ขาดทุนจริงทุกสาขา", "ช่วง 6 เดือน (มี.ค.–ส.ค.) ทำ GP ติดลบ -53,860 บาท แต่สร้างของเสียถึง 54.1% ของทั้งบริษัท (334,937 บาท) ราคาคุ้มทุนจริงคือ 110 บาท vs ขาย 89 บาท"),
            ("04", "ลาดพร้าวเป็นจุดรั่วไหลใหญ่สุดของเครือ", "ขาดทุน OP -620,840 บาท/ปี รายได้ต่ำกว่าจุดคุ้มทุน -224.9K บาท/เดือน และอัตราของเสียรวมสูงถึง 8.3% (สาขาอื่น ~5.1%)"),
            ("05", "โปรโมชันลดแรงเกินจุดคุ้มทุนและกะดึกไม่คุ้ม", "RC103 ต้องเพิ่มยอด +58.4% จึงคุ้มทุนแต่มียอดขึ้นจริง +15.7% ขณะที่ช่วง 03:00–05:59 น. ขายได้เพียง 2.9–6.4 แก้ว/คืน/สาขา (CM 40–88 บาท/คืน)"),
        ],
        "roadmap_hdr": "แผนปฏิบัติการ 90 วัน (90-Day Execution Plan)",
        "roadmap": [
            ("เดือนที่ 1", "หยุดจุดเลือดไหลทันที", "ถอด MixedBerryPremium ออกจากทุกสาขา ยกเลิก RC103 และปรับจำกัด RC101 เฉพาะ 3 เมนูหลักบน Grab พร้อมปรับราคา Watermelon/Pineapple/Guava/PassionFruit", "GP% ≥ 26% · ของเสียเบอร์รี่ = 0"),
            ("เดือนที่ 2", "ปรับระบบสต็อกและเวลาเปิด–ปิด", "ใช้ Par Level แยกวันธรรมดา–วันหยุด (พัทยาเผื่อ +20% เสาร์–อาทิตย์) ทดลองปรับเวลาช่วง 03:00–05:59 น. และเจรจาสัญญาต้นทุนผลไม้เสาวรส", "Waste Rate ≤ 4.0% · CM กะดึกไม่ติดลบ"),
            ("เดือนที่ 3", "รวมครัวกรุงเทพฯ และติดตาม KPI", "ปิดสาขา BKK Ladprao หลังตรวจค่าใช้จ่ายครั้งเดียว (ค่าชดเชย/สัญญาเช่า) ย้ายลูกค้าสู่ Sukhumvit ด้วยโปร Retention และทบทวนงบตามฤดูกาล", "OP 3 เดือน ≥ +141K · Retention ≥ 30%"),
        ],
        "dl_exec_btn": "ดาวน์โหลดตารางเทียบ 3 แผน (CSV)",
        "p2_eye": "FINANCIAL PERFORMANCE",
        "p2_title": "โครงสร้างรายได้ ต้นทุน และอัตรากำไรรายเดือน",
        "p2_sub": "เจาะลึกสาเหตุที่ช่วง มิ.ย.–ส.ค. 2026 ขาดทุนหนักกว่าปีก่อนแม้รายได้สูงกว่าเกือบ 3 แสนบาท/เดือน",
        "p2_k1": ("ยอดสูงสุด vs ต่ำสุด", "4.03M vs 1.91M", "ห่างกัน 2.11 เท่า (เม.ย. vs ก.ย.)"),
        "p2_k2": ("GP% ต.ค.–ก.ย. vs มิ.ย.–ส.ค.", "26.5% → 19.8%", "หดตัว -6.8 pp จากต้นทุนผลไม้"),
        "p2_k3": ("มูลค่าของเสียทั้งปี", "859,851", "2.8% ของรายได้รวมทั้งปี"),
        "p2_k4": ("กำไรช่วงหน้าร้อน (มี.ค.–พ.ค.)", "+702,563", "อีก 9 เดือนที่เหลือรวม -1,105,823"),
        "op_t": "กำไร / ขาดทุนจากการดำเนินงานรายเดือน (THB)",
        "op_s": "กำไรเฉพาะ ม.ค. และ มี.ค.–พ.ค. (4 เดือน) ส่วน มิ.ย.–ส.ค. ติดลบหนักขึ้นทุกเดือน",
        "gpm_t": "แนวโน้มอัตรากำไรขั้นต้นรายเดือน (GP Margin %)",
        "gpm_s": "ร่วงแตะจุดต่ำสุด 19.1% ในเดือน ส.ค. 2026",
        "cost_t": "โครงสร้างต้นทุนผันแปรรายเดือน (THB)",
        "cost_s": "ค่าคอมฯ แพลตฟอร์มและผลไม้คือ 2 ต้นทุนหลักที่กินส่วนแบ่งสูงสุด",
        "fc_t": "ความผันผวนต้นทุนผลไม้รายสัปดาห์ (บาท / แก้ว)",
        "fc_s": "53 สัปดาห์ (ก.ย. 2025 – ส.ค. 2026) · เสาวรส +48.4% และมิกซ์เบอร์รี่แตะ 54.01 บาท",
        "pnl_hdr": "ตารางงบกำไรขาดทุนรายเดือน (THB)",
        "cost_labels": ["ค่าคอมฯ แพลตฟอร์ม", "ต้นทุนผลไม้", "บรรจุภัณฑ์", "ค่าแรงผันแปร", "ของเสีย"],
        "p3_eye": "KITCHEN & SKU PORTFOLIO",
        "p3_title": "ประสิทธิภาพรายสาขาและพอร์ตเมนู",
        "p3_sub": "เปรียบเทียบจุดคุ้มทุนรายสาขา และยืนยันผลกระทบของแต่ละเมนูแบบข้ามสาขา",
        "be_t": "รายได้เฉลี่ยต่อเดือน vs จุดคุ้มทุนรายสาขา (THB/เดือน)",
        "be_s": "พัทยาทั้ง 2 สาขาเกินจุดคุ้มทุน ส่วน กทม. ต่ำกว่าจุดคุ้มทุนทั้งคู่",
        "act_rev": "รายได้จริง/เดือน",
        "be_rev": "จุดคุ้มทุน/เดือน",
        "gp_hm_t": "กำไรขั้นต้น (GP) แยกสาขา × เมนู ทั้งปี (THB)",
        "gp_hm_s": "ยืนยันว่า MixedBerryPremium ติดลบทุกสาขา ไม่ใช่เฉพาะลาดพร้าว",
        "sku6m_t": "เทียบเมนูในช่วงเดียวกัน (มี.ค.–ส.ค. 2026)",
        "sku6m_s": "กำไรขั้นต้น vs มูลค่าของเสีย (THB) — เบอร์รี่กินของเสีย 54.1% ของทั้งบริษัท",
        "gp_6m": "กำไรขั้นต้น 6 เดือน",
        "waste_6m": "ต้นทุนของเสีย 6 เดือน",
        "wr_hm_t": "อัตราของเสีย (%) แยกสาขา × เมนู",
        "wr_hm_s": "ลาดพร้าวมีอัตราของเสียสูงกว่าสาขาอื่นอย่างชัดเจนในทุกเมนู",
        "br_tbl": "สรุปงบกำไรขาดทุนรายสาขา (12 เดือน)",
        "sku_tbl": "สรุปกำไรและมาร์จิ้นรายเมนู (12 เดือน)",
        "p4_eye": "DEMAND, PRICING & PROMOTIONS",
        "p4_title": "พฤติกรรมดีมานด์ โครงสร้างราคา และผลกระทบโปรโมชัน",
        "p4_sub": "แยกวิเคราะห์ช่วงเวลาขายดี ราคาคุ้มทุนต่อแก้ว และประสิทธิภาพแต่ละแคมเปญ",
        "p4_tabs": ["ดีมานด์และเวลาทำการ", "ต้นทุนและราคาต่อแก้ว", "โปรโมชันและแพลตฟอร์ม"],
        "hr_t": "การกระจายยอดขายเฉลี่ยรายชั่วโมงตลอด 24 ชม. (แก้ว/วัน)",
        "hr_s": "พีค 2 ช่วง: เที่ยง 11–13 น. (22.5%) และดึก 21–23 น. (23.1%) · ตี 3–ตี 6 เพียง 1.2%",
        "wdwe_t": "ยอดขายเฉลี่ยวันธรรมดา vs เสาร์–อาทิตย์ (แก้ว/วัน)",
        "wdwe_s": "พัทยาโต +20.0% ถึง +20.4% วันหยุด ส่วน กทม. แทบไม่ต่าง (+0.4% ถึง +1.2%)",
        "wd_lbl": "วันธรรมดา (จ.–ศ.)",
        "we_lbl": "เสาร์–อาทิตย์",
        "dow_t": "ยอดขายเฉลี่ยรายวันในสัปดาห์ (แก้ว/วัน)",
        "dow_s": "วันอังคารสูงกว่าวันธรรมดาอื่นเพราะ Double Day (RC102) ตรงวันอังคาร 5 จาก 12 ครั้ง",
        "ln_t": "สรุปผลการดำเนินงานช่วงกะดึก 03:00–05:59 น.",
        "ln_s": "รายได้และกำไรก่อนหักค่าเช่าแทบไม่คุ้มค่าแรงกะดึกและค่าไฟ",
        "ue_t": "โครงสร้างต้นทุน vs ราคาขายจริง เดือน ส.ค. 2026 (บาท/แก้ว)",
        "ue_s": "MixedBerryPremium ขาดทุน -17.07 บาท/แก้ว (คุ้มทุนจริง 110.01 บาท vs ขาย 89 บาท)",
        "ue_tbl": "เทียบราคาปัจจุบัน (ส.ค.) vs ราคาข้อเสนอ Plan A (บาท/แก้ว)",
        "plat_t": "เปรียบเทียบกำไรต่อแก้วระหว่างแพลตฟอร์ม (Grab vs LINE MAN)",
        "plat_s": "Grab ค่าคอมฯ 24% ทำ CM 15.42 บาท/แก้ว สูงกว่า LINE MAN (30%) อยู่ +3.00 บาท/แก้ว",
        "promo_hm_t": "กำไรก่อนของเสีย (CM) ต่อแก้ว: เมนู × รหัสโปรโมชัน (บาท)",
        "promo_hm_s": "MixedBerryPremium ยิ่งจัดโปรยิ่งขาดทุน (RC102 = -1.18, RC103 = -4.11 บาท/แก้ว)",
        "be_lift_t": "ยอดขายที่ต้องเพิ่มขึ้นเพื่อเสมอตัว (Break-Even Lift %)",
        "be_lift_s": "RC103 ต้องการยอดเพิ่ม +58.4% แต่เพิ่มจริงแค่ +15.7% จึงไม่คุ้มทุน",
        "ue_labels": ["ค่าคอมฯ", "ต้นทุนผลไม้", "บรรจุภัณฑ์", "ค่าแรง", "ของเสีย", "ราคาขายจริง"],
        "p5_eye": "FORECAST, SIMULATOR & PAR LEVELS",
        "p5_title": "พยากรณ์ 3 เดือน และตัวจำลองแผนธุรกิจ",
        "p5_sub": "เปรียบเทียบ Baseline, Plan A (4 สาขา) และ Plan B (รวมครัว 3 สาขา) ช่วง ก.ย.–พ.ย. 2026",
        "sim_hdr": "ตัวจำลองสถานการณ์ (Interactive Turnaround Simulator)",
        "sim_sub": "ปรับสมมติฐานด้านล่างเพื่อทดสอบความทนทานของกำไร 3 เดือน (คำนวณตรงตามสูตรโมเดล)",
        "sim_consolidate": "รวมครัวกรุงเทพฯ (ปิด BKK Ladprao — Plan B)",
        "sim_shock": "ความผันผวนยอดขาย (Vol Shock %)",
        "sim_ret": "อัตราคงเหลือลูกค้าลาดพร้าว (Retention %)",
        "sim_wcut": "เป้าลดของเสีย (Waste Cut %)",
        "sim_op": "กำไรจากการดำเนินงาน (3 เดือน)",
        "sim_gp": "กำไรขั้นต้น (3 เดือน)",
        "sim_rev": "รายได้รวม (3 เดือน)",
        "sim_waste": "ต้นทุนของเสีย (3 เดือน)",
        "cmp_t": "เปรียบเทียบงบ 3 เดือนระหว่าง 3 แผนหลัก (THB)",
        "cmp_s": "Plan B ลด Fixed Overhead -420K และลดของเสีย -71.4% (-172K)",
        "sb_t": "Sensitivity — Plan B OP (THB): Vol Shock × Retention %",
        "sb_s": "แม้ยอดขายหด -5% หาก Retention ≥ 15% แผน B ยังมีกำไร",
        "sa_t": "Sensitivity — Plan A OP (THB): Vol Shock × Waste Cut %",
        "sa_s": "ถ้าไม่ปิดลาดพร้าว ต้องพึ่งยอดขายโตเกิน +5% จึงจะพ้นจุดขาดทุน",
        "par_hdr": "ตารางสต็อกขั้นต่ำรายวัน (Daily Par Levels) และยอดจัดซื้อ 3 เดือน",
        "par_branch": "เลือกสาขา",
        "par_plan": "เลือกรูปแบบแผน",
        "all_branches": "ทุกสาขา",
        "dl_par_btn": "ดาวน์โหลดตาราง Par Level (CSV)",
        "p6_eye": "DATA GOVERNANCE & ASSUMPTIONS",
        "p6_title": "ความถูกต้องข้อมูล สมมติฐาน และบันทึกการคลีน",
        "p6_sub": "โปร่งใสทุกขั้นตอนตั้งแต่การตรวจสอบความสมบูรณ์ของข้อมูลไปจนถึงข้อจำกัดก่อนตัดสินใจจริง",
        "gk1": ("แถวข้อมูลสะอาด (orders_clean)", "123,654", "ลบแถวซ้ำ 372 แถว และรายการที่ไม่ใช่เมนูหลัก 370 แถว"),
        "gk2": ("ผลต่างกระทบยอดคงเหลือ", "2 แก้ว / 98 THB", "0.0003% ของรายได้รวม (ยอมรับได้)"),
        "gk3": ("ความเชื่อมโยงต้นทุน (Lookup)", "0 Error", "แก้ปัญหา Row Shift และ Backfill วันแรก 1 มี.ค. ครบ"),
        "gk4": ("บันทึกการตรวจสอบทั้งหมด", "14 รายการ", "ดูรายละเอียดด้านล่าง"),
        "assump_hdr": "สมมติฐานและข้อควรระวังก่อนตัดสินใจจริง",
        "assump_items": [
            ("ต้นทุนครั้งเดียวของการปิดสาขา", "โมเดล Plan B ยังไม่รวมค่าชดเชยพนักงาน ค่าขนย้าย หรือค่าปรับยกเลิกสัญญาเช่า BKK Ladprao — ต้องเช็กเพิ่มเติมก่อนลงมือจริง"),
            ("ข้อมูล MixedBerryPremium ไม่ครบปี", "เมนูนี้เปิดตัววันที่ 1 มี.ค. 2026 จึงมีข้อมูลจริงราว 6 เดือน (ตารางเทียบ SKU จึงแยกช่วงเวลาเดียวกัน มี.ค.–ส.ค. เพื่อความเป็นธรรม)"),
            ("สมมติฐานการปรับราคา (Plan A)", "อิงต้นทุนผลไม้เดือน ส.ค. ซึ่งเป็นช่วงพีค และใช้สมมติฐานยอดขายลด 5% (4 เมนูหลัก) / 10% (เสาวรส) เป็นค่าตั้งต้นเบื้องต้น"),
            ("ข้อจำกัดการวัดผลลูกค้าใหม่ (RC102)", "ไฟล์ไม่มี User ID จึงยังไม่สามารถยืนยันอัตราการกลับมาซื้อซ้ำของแคมเปญ Double Day ได้ รวมถึงมีวันจัดโปรซ้อนกัน 1 วัน (17 มิ.ย. 2026)"),
        ],
        "log_hdr": "บันทึกการทำความสะอาดข้อมูล (Cleaning Log)",
        "log_note": "ข้อความรายละเอียดแสดงตามต้นฉบับในไฟล์ Excel",
    },
    "en": {
        "brand_sub": f"Executive Business Review · {CLIENT_NAME}",
        "period": "Sep 2025 – Aug 2026  ·  Forecast Sep – Nov 2026",
        "nav_hdr": "NAVIGATION",
        "pref_hdr": "PREFERENCES",
        "lang_label": "Language",
        "theme_label": "Appearance",
        "light_opt": "Light",
        "dark_opt": "Dark",
        "meta_prepared": "Prepared by",
        "meta_source": "Workbook",
        "nav": [
            "01  Executive Summary",
            "02  Financial Performance",
            "03  Kitchen & SKU Portfolio",
            "04  Demand, Pricing & Promo",
            "05  Forecast & Simulator",
            "06  Governance & Audit",
            "07  SLAVE (ทาส) · AI Assistant",
        ],
        "p1_eye": "EXECUTIVE SUMMARY",
        "p1_title": "Business Diagnostic & 90-Day Turnaround Plan",
        "p1_sub": "FY25–26 posted a -403K THB operating loss. Plan B restores +141K THB quarterly operating profit (+853K THB vs. Baseline).",
        "p1_k1_lbl": "12M Gross Revenue (THB)",
        "p1_k1_sub": "-3.9% vs. 32.40M flat budget",
        "p1_k2_lbl": "Gross Profit / GP Margin",
        "p1_k2_sub": "-9.1% vs. 8.40M GP budget",
        "p1_k3_lbl": "12M Operating Profit (THB)",
        "p1_k3_sub": "Profitable in 4 of 12 months",
        "p1_k4_lbl": "Plan B 3M Forecast OP",
        "p1_k4_sub": "+852,810 improvement vs. Baseline",
        "p1_c1_t": "Monthly Revenue vs. Flat Budget (2.70M / Month)",
        "p1_c1_s": "Summer revenue peaks 2.1x above trough; only Mar–May beat target.",
        "p1_c2_t": "3-Month Operating Profit Bridge (Sep–Nov 2026)",
        "p1_c2_s": "Baseline to Plan A and consolidated Plan B (THB)",
        "wf_base": "Baseline<br>(4 Kitchens)",
        "wf_a": "Plan A Impact<br>(Price/Promo/Waste)",
        "wf_b": "Consolidation<br>(Close Ladprao)",
        "wf_final": "Plan B<br>(3 Kitchens)",
        "rev_lbl": "Actual Revenue",
        "bud_lbl": "Flat Budget (2.70M)",
        "findings_hdr": "Five Key Findings for Management",
        "findings": [
            ("01", "Flat Budget Ignores 2.1x Seasonality", "Revenue swings from 1.91M (Sep) to 4.03M (Apr), yet management uses a static 2.70M monthly target, distorting monthly variance reviews."),
            ("02", "Fruit Cost Inflation Compressed H2 Margin", "GP% dropped from 26.5% (Sep–Oct) to 19.8% (Jun–Aug) as Passion Fruit cost surged +48.4% and Mixed Berry peaked at 54.01 THB/cup."),
            ("03", "Mixed Berry Loses Money in Every Kitchen", "Over Mar–Aug 2026, Mixed Berry generated -53,860 THB GP while driving 54.1% of total waste (334,937 THB). Break-even price is 110 THB vs. 89 list."),
            ("04", "BKK Ladprao Is the Primary Margin Leak", "Annual operating loss of -620,840 THB, trailing break-even revenue by -224.9K THB/month, with 8.3% total waste rate (vs. ~5.1% elsewhere)."),
            ("05", "Over-Discounting & Weak Overnight Volume", "RC103 requires +58.4% lift to break even vs. +15.7% actual. Hours 03:00–05:59 sell only 2.9–6.4 cups/night/kitchen (40–88 THB CM/night)."),
        ],
        "roadmap_hdr": "90-Day Execution Roadmap",
        "roadmap": [
            ("Month 1", "Stop Margin Leakage", "Delist Mixed Berry system-wide, discontinue RC103, restrict RC101 to core 3 SKUs on Grab, and execute phased price realignment on 4 retained SKUs.", "GP% ≥ 26% · Berry waste = 0"),
            ("Month 2", "Re-engineer Inventory & Hours", "Deploy weekday/weekend Par Levels (Pattaya +20% weekend lift), pilot reduced overnight hours (03:00–05:59), and hedge Passion Fruit supply.", "Waste Rate ≤ 4.0% · Positive night CM"),
            ("Month 3", "Consolidate BKK & Track Retention", "Execute BKK Ladprao closure subject to one-time exit cost audit, migrate demand to Sukhumvit via retention offers, and reset seasonal budgets.", "3M OP ≥ +141K · Retention ≥ 30%"),
        ],
        "dl_exec_btn": "Download 3-Plan Summary (CSV)",
        "p2_eye": "FINANCIAL PERFORMANCE",
        "p2_title": "Monthly Revenue, Cost Structure & Margin Dynamics",
        "p2_sub": "Why Jun–Aug 2026 lost more per month than Sep–Oct 2025 despite generating nearly 300K THB higher monthly sales.",
        "p2_k1": ("Peak vs. Trough Month", "4.03M vs. 1.91M", "2.11x swing (Apr vs. Sep)"),
        "p2_k2": ("GP% Sep–Oct vs. Jun–Aug", "26.5% → 19.8%", "-6.8 pp fruit-cost compression"),
        "p2_k3": ("Annual Waste Cost (THB)", "859,851", "2.8% of total gross revenue"),
        "p2_k4": ("Summer OP (Mar–May)", "+702,563", "Remaining 9 months: -1,105,823"),
        "op_t": "Monthly Operating Profit / Loss (THB)",
        "op_s": "Only Jan and Mar–May turned positive; losses deepened steadily Jun–Aug.",
        "gpm_t": "Monthly Gross Profit Margin Trajectory (%)",
        "gpm_s": "Compressed to an annual low of 19.1% in August 2026.",
        "cost_t": "Monthly Variable Cost Breakdown (THB)",
        "cost_s": "Platform commissions and fruit COGS dominate total variable spend.",
        "fc_t": "Weekly Fruit Cost Volatility (THB / Cup)",
        "fc_s": "53 weeks (Sep 2025 – Aug 2026) · Passion Fruit +48.4%, Mixed Berry peaked at 54.01 THB.",
        "pnl_hdr": "Monthly P&L Statement (THB)",
        "cost_labels": ["Commission", "Fruit COGS", "Packaging", "Variable Labor", "Waste"],
        "p3_eye": "KITCHEN & SKU PORTFOLIO",
        "p3_title": "Kitchen Unit Economics & SKU Portfolio",
        "p3_sub": "Break-even positioning across 4 central kitchens and cross-branch profitability matrix.",
        "be_t": "Monthly Revenue vs. Break-Even Threshold (THB / Month)",
        "be_s": "Both Pattaya kitchens operate above break-even; both BKK kitchens fall short.",
        "act_rev": "Actual Rev / Mo",
        "be_rev": "Break-Even Rev / Mo",
        "gp_hm_t": "Full-Year Gross Profit Matrix: Kitchen × SKU (THB)",
        "gp_hm_s": "Mixed Berry posts negative gross profit across every single kitchen.",
        "sku6m_t": "Same-Period SKU Comparison (Mar–Aug 2026)",
        "sku6m_s": "Gross profit vs. waste cost (THB) — Mixed Berry accounts for 54.1% of 6M waste.",
        "gp_6m": "6M Gross Profit",
        "waste_6m": "6M Waste Cost",
        "wr_hm_t": "Waste Rate (%) Matrix: Kitchen × SKU",
        "wr_hm_s": "BKK Ladprao experiences materially higher spoilage on every SKU.",
        "br_tbl": "Kitchen P&L Summary (12 Months)",
        "sku_tbl": "SKU Profitability Summary (12 Months)",
        "p4_eye": "DEMAND, PRICING & PROMOTIONS",
        "p4_title": "Demand Patterns, Unit Pricing & Promo Effectiveness",
        "p4_sub": "Actionable operational signals across day-parts, pricing elasticity, and platform mix.",
        "p4_tabs": ["Demand & Hours", "Unit Economics", "Promo & Platform"],
        "hr_t": "Average Hourly Order Volume (Cups / Day)",
        "hr_s": "Two peaks: Lunch 11–13 (22.5%) & Late Night 21–23 (23.1%) · 03–05 = 1.2%",
        "wdwe_t": "Weekday vs. Weekend Average Volume (Cups / Day)",
        "wdwe_s": "Pattaya lifts +20.0% to +20.4% on weekends; BKK stays flat (+0.4% to +1.2%).",
        "wd_lbl": "Weekday (Mon–Fri)",
        "we_lbl": "Weekend (Sat–Sun)",
        "dow_t": "Day-of-Week Average Volume (Cups / Day)",
        "dow_s": "Tuesday anomaly driven by 5 of 12 Double Day (RC102) promos falling on Tuesday.",
        "ln_t": "Overnight Window Audit (03:00–05:59)",
        "ln_s": "Pre-rent contribution margin barely offsets overnight labor and utilities.",
        "ue_t": "August 2026 Unit Cost Stack vs. Realized Price (THB / Cup)",
        "ue_s": "Mixed Berry loses -17.07 THB/cup (110.01 break-even vs. 89 list price).",
        "ue_tbl": "Current (Aug 2026) vs. Proposed Plan A Pricing (THB / Cup)",
        "plat_t": "Platform Contribution Comparison (Grab vs. LINE MAN)",
        "plat_s": "Grab (24% comm) earns 15.42 THB/cup CM vs. LINE MAN (30%) at 12.42 THB/cup.",
        "promo_hm_t": "Contribution Margin / Cup: SKU × Promo Code (THB)",
        "promo_hm_s": "Discounting Mixed Berry pushes CM negative (RC102: -1.18, RC103: -4.11 THB).",
        "be_lift_t": "Required Volume Lift to Break Even on CM (%)",
        "be_lift_s": "RC103 demands +58.4% lift vs. only +15.7% realized.",
        "ue_labels": ["Commission", "Fruit COGS", "Packaging", "Labor", "Waste", "Realized Price"],
        "p5_eye": "FORECAST, SIMULATOR & PAR LEVELS",
        "p5_title": "3-Month Forecast & Turnaround Simulator",
        "p5_sub": "Comparing Baseline, Plan A (4 kitchens), and Plan B (3 kitchens) for Sep–Nov 2026.",
        "sim_hdr": "Interactive Turnaround Simulator",
        "sim_sub": "Stress-test 3-month operating profit using the exact model relationships from Excel.",
        "sim_consolidate": "Consolidate BKK Kitchens (Close Ladprao — Plan B)",
        "sim_shock": "Demand Shock (Vol Shock %)",
        "sim_ret": "Ladprao Customer Retention (%)",
        "sim_wcut": "Waste Reduction Target (%)",
        "sim_op": "Operating Profit (3M)",
        "sim_gp": "Gross Profit (3M)",
        "sim_rev": "Gross Revenue (3M)",
        "sim_waste": "Waste Cost (3M)",
        "cmp_t": "3-Month P&L Comparison Across Scenarios (THB)",
        "cmp_s": "Plan B cuts fixed overhead by -420K and waste cost by -71.4% (-172K).",
        "sb_t": "Sensitivity — Plan B OP (THB): Vol Shock × Retention %",
        "sb_s": "Even under -5% volume shock, Plan B stays profitable at ≥15% retention.",
        "sa_t": "Sensitivity — Plan A OP (THB): Vol Shock × Waste Cut %",
        "sa_s": "Without consolidation, Plan A requires >+5% volume lift to break even.",
        "par_hdr": "Daily Par Level Schedule & 3-Month Procurement",
        "par_branch": "Kitchen Filter",
        "par_plan": "Plan View",
        "all_branches": "All Kitchens",
        "dl_par_btn": "Download Par Levels (CSV)",
        "p6_eye": "DATA GOVERNANCE & ASSUMPTIONS",
        "p6_title": "Data Audit, Key Assumptions & Cleaning Log",
        "p6_sub": "Full transparency on data reconciliation, modeling caveats, and transformation lineage.",
        "gk1": ("Clean Order Rows", "123,654", "372 duplicates & 370 non-core rows removed"),
        "gk2": ("Reconciliation Variance", "2 cups / 98 THB", "0.0003% of gross revenue (accepted)"),
        "gk3": ("Lookup Integrity", "0 Errors", "Row shifts corrected; Mar 1 launch backfilled"),
        "gk4": ("Audit Log Entries", "14 Items", "Documented below"),
        "assump_hdr": "Key Modeling Caveats & Limitations",
        "assump_items": [
            ("One-Time Closure Costs Excluded", "Plan B excludes severance, relocation, and lease-break penalties for BKK Ladprao — validate prior to execution."),
            ("Partial-Year SKU History", "MixedBerryPremium launched on Mar 1, 2026 (~6M actuals). Portfolio comparisons isolate Mar–Aug for apples-to-apples fairness."),
            ("Price Elasticity Assumptions", "Plan A uses August peak fruit costs and conservative initial demand factors (0.95 for core 4 SKUs, 0.90 for Passion Fruit)."),
            ("No Customer ID Tracking", "Absence of user-level IDs prevents verifying repeat purchase rates from RC102 Double Day promos. One promo overlap occurred on Jun 17, 2026."),
        ],
        "log_hdr": "Data Cleaning Log",
        "log_note": "Entries are rendered verbatim from the source workbook (Thai).",
    },
}


def inject_theme_css(P: dict, is_dark: bool):
    active_fg = "#0C120F" if is_dark else "#FFFFFF"
    color_scheme = "dark" if is_dark else "light"
    shadow = "0 1px 2px rgba(0,0,0,0.32)" if is_dark else "0 1px 2px rgba(21,31,26,0.05)"
    st.markdown(
        f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Noto+Sans+Thai:wght@300;400;500;600;700&family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap');

:root {{
  color-scheme: {color_scheme};
  --bg: {P['bg']};
  --surface: {P['surface']};
  --surface-alt: {P['surface_alt']};
  --sidebar-bg: {P['sidebar_bg']};
  --border: {P['border']};
  --border-strong: {P['border_strong']};
  --text: {P['text']};
  --text-muted: {P['text_muted']};
  --text-subtle: {P['text_subtle']};
  --primary: {P['primary']};
  --primary-soft: {P['primary_soft']};
  --gold: {P['gold']};
  --gold-soft: {P['gold_soft']};
  --neg: {P['neg']};
  --neg-soft: {P['neg_soft']};
  --badge-bg: {P['badge_bg']};
  --shadow: {shadow};
}}

html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {{
  background-color: {P['bg']} !important;
  color: {P['text']} !important;
  font-family: 'Plus Jakarta Sans', 'Noto Sans Thai', -apple-system, BlinkMacSystemFont, sans-serif !important;
}}

p, h1, h2, h3, h4, h5, label, input, textarea, button, li, td, th,
[data-testid="stMarkdownContainer"], [data-testid="stText"] {{
  font-family: 'Plus Jakarta Sans', 'Noto Sans Thai', -apple-system, BlinkMacSystemFont, sans-serif;
}}

[data-testid="stIconMaterial"], .material-symbols-rounded, .material-symbols-outlined,
button[kind="header"] span, [data-testid="collapsedControl"] span {{
  font-family: 'Material Symbols Rounded' !important;
}}

header[data-testid="stHeader"] {{
  background-color: transparent !important;
}}
header[data-testid="stHeader"] button,
header[data-testid="stHeader"] span,
header[data-testid="stHeader"] svg {{
  color: {P['text_muted']} !important;
  fill: {P['text_muted']} !important;
}}
#MainMenu, footer {{
  visibility: hidden;
}}

.block-container {{
  padding-top: 2.1rem !important;
  padding-bottom: 3rem !important;
  padding-left: 2.4rem !important;
  padding-right: 2.4rem !important;
  max-width: 1440px !important;
}}

section[data-testid="stSidebar"],
section[data-testid="stSidebar"] > div,
[data-testid="stSidebarContent"],
[data-testid="stSidebarUserContent"] {{
  background-color: {P['sidebar_bg']} !important;
  color: {P['text']} !important;
}}
section[data-testid="stSidebar"] {{
  border-right: 1px solid {P['border']} !important;
}}
section[data-testid="stSidebar"] > div {{
  padding-top: 1.4rem !important;
}}
section[data-testid="stSidebar"] hr {{
  border-color: {P['border']} !important;
  margin: 1rem 0 !important;
}}

.sb-brand {{
  display: flex;
  align-items: center;
  gap: 11px;
  padding: 0 2px 14px 2px;
  border-bottom: 1px solid {P['border']};
  margin-bottom: 14px;
}}
.sb-mono {{
  width: 38px;
  height: 38px;
  border-radius: 9px;
  background: {P['primary']};
  color: {active_fg};
  display: flex;
  align-items: center;
  justify-content: center;
  font-weight: 700;
  font-size: 12px;
  letter-spacing: 0.04em;
  flex-shrink: 0;
  border-bottom: 2px solid {P['gold']};
}}
.sb-title {{
  font-size: 15px;
  font-weight: 700;
  color: {P['text']};
  line-height: 1.15;
  letter-spacing: -0.01em;
}}
.sb-sub {{
  font-size: 11px;
  color: {P['text_muted']};
  margin-top: 2px;
  line-height: 1.3;
}}
.sb-section {{
  font-size: 10px;
  font-weight: 600;
  letter-spacing: 0.11em;
  text-transform: uppercase;
  color: {P['text_subtle']};
  margin: 12px 0 6px 2px;
}}
.sb-meta {{
  background: {P['surface']};
  border: 1px solid {P['border']};
  border-radius: 8px;
  padding: 10px 12px;
  margin-top: 12px;
  font-size: 11.5px;
  color: {P['text_muted']};
  line-height: 1.5;
}}
.sb-meta strong {{
  color: {P['text']};
  font-weight: 600;
}}

section[data-testid="stSidebar"] [data-testid="stCaptionContainer"],
section[data-testid="stSidebar"] [data-testid="stCaptionContainer"] p,
section[data-testid="stSidebar"] .stCaption,
section[data-testid="stSidebar"] .stCaption p,
section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p,
section[data-testid="stSidebar"] small {{
  color: {P['text_muted']} !important;
  -webkit-text-fill-color: {P['text_muted']} !important;
  font-size: 11.5px !important;
  font-weight: 500 !important;
}}

section[data-testid="stSidebar"] [role="radiogroup"] {{
  gap: 4px !important;
}}
section[data-testid="stSidebar"] [role="radiogroup"] label {{
  background-color: transparent !important;
  border: 1px solid transparent !important;
  border-radius: 7px !important;
  padding: 7px 10px !important;
  margin: 0 !important;
  cursor: pointer !important;
  transition: background-color 0.15s ease, border-color 0.15s ease !important;
}}
section[data-testid="stSidebar"] [role="radiogroup"] label:hover {{
  background-color: {P['primary_soft']} !important;
}}
section[data-testid="stSidebar"] [role="radiogroup"] label p,
section[data-testid="stSidebar"] [role="radiogroup"] label span,
section[data-testid="stSidebar"] [role="radiogroup"] label div {{
  color: {P['text_muted']} !important;
  -webkit-text-fill-color: {P['text_muted']} !important;
}}
section[data-testid="stSidebar"] [role="radiogroup"] label [data-testid="stMarkdownContainer"] p {{
  font-size: 13px !important;
  font-weight: 500 !important;
  margin: 0 !important;
}}
section[data-testid="stSidebar"] [role="radiogroup"] label:hover p,
section[data-testid="stSidebar"] [role="radiogroup"] label:hover span {{
  color: {P['text']} !important;
  -webkit-text-fill-color: {P['text']} !important;
}}
section[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) {{
  background-color: {P['primary_soft']} !important;
  border-color: {P['border_strong']} !important;
}}
section[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) p,
section[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) span,
section[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) [data-testid="stMarkdownContainer"] p {{
  color: {P['primary']} !important;
  -webkit-text-fill-color: {P['primary']} !important;
  font-weight: 600 !important;
}}
section[data-testid="stSidebar"] label[data-baseweb="radio"] > div:first-of-type {{
  border-color: {P['text_subtle']} !important;
  background-color: transparent !important;
}}
section[data-testid="stSidebar"] label[data-baseweb="radio"]:has(input:checked) > div:first-of-type {{
  border-color: {P['primary']} !important;
  background-color: {P['primary']} !important;
}}
section[data-testid="stSidebar"] label[data-baseweb="radio"]:has(input:checked) > div:first-of-type > div {{
  background-color: {active_fg} !important;
}}

.page-hdr {{
  display: flex;
  justify-content: space-between;
  align-items: flex-end;
  gap: 16px;
  padding-bottom: 16px;
  margin-bottom: 20px;
  border-bottom: 1px solid {P['border']};
  flex-wrap: wrap;
}}
.page-eye {{
  font-size: 10.5px;
  font-weight: 700;
  letter-spacing: 0.13em;
  color: {P['gold']};
  text-transform: uppercase;
  margin-bottom: 4px;
}}
.page-title {{
  font-size: 25px;
  font-weight: 700;
  letter-spacing: -0.02em;
  color: {P['text']};
  line-height: 1.2;
  margin: 0;
}}
.page-sub {{
  font-size: 13.5px;
  color: {P['text_muted']};
  margin: 6px 0 0 0;
  line-height: 1.5;
  max-width: 820px;
}}
.period-pill {{
  background: {P['badge_bg']};
  border: 1px solid {P['border']};
  color: {P['text_muted']};
  font-size: 11.5px;
  font-weight: 500;
  padding: 5px 12px;
  border-radius: 999px;
  white-space: nowrap;
  font-variant-numeric: tabular-nums;
}}

.kpi-card {{
  background: {P['surface']};
  border: 1px solid {P['border']};
  border-radius: 10px;
  padding: 16px 18px 15px 18px;
  box-shadow: {shadow};
  height: 100%;
  transition: border-color 0.15s ease;
}}
.kpi-card:hover {{
  border-color: {P['border_strong']};
}}
.kpi-lbl {{
  font-size: 11px;
  font-weight: 600;
  letter-spacing: 0.04em;
  color: {P['text_muted']};
  text-transform: uppercase;
  margin-bottom: 8px;
}}
.kpi-val {{
  font-size: 25px;
  font-weight: 700;
  color: {P['text']};
  letter-spacing: -0.02em;
  line-height: 1.15;
  font-variant-numeric: tabular-nums;
  margin-bottom: 8px;
}}
.kpi-pill {{
  display: inline-block;
  font-size: 11.5px;
  font-weight: 500;
  padding: 2px 8px;
  border-radius: 5px;
  line-height: 1.4;
  font-variant-numeric: tabular-nums;
}}
.pill-pos {{ background: {P['primary_soft']}; color: {P['primary']}; }}
.pill-neg {{ background: {P['neg_soft']}; color: {P['neg']}; }}
.pill-gold {{ background: {P['gold_soft']}; color: {P['gold']}; }}
.pill-neu {{ background: {P['surface_alt']}; color: {P['text_muted']}; }}

.sec-hdr {{
  margin-top: 22px;
  margin-bottom: 10px;
  font-size: 14px;
  font-weight: 700;
  color: {P['text']};
  letter-spacing: -0.01em;
  display: flex;
  align-items: center;
  gap: 8px;
}}
.sec-hdr::before {{
  content: "";
  display: inline-block;
  width: 3px;
  height: 14px;
  background: {P['gold']};
  border-radius: 2px;
}}
.chart-head {{
  padding: 12px 14px 2px 14px;
}}
.chart-title {{
  font-size: 13.5px;
  font-weight: 600;
  color: {P['text']};
  letter-spacing: -0.01em;
  line-height: 1.3;
}}
.chart-sub {{
  font-size: 11.8px;
  color: {P['text_muted']};
  margin-top: 2px;
  line-height: 1.4;
}}

[data-testid="stVerticalBlockBorderWrapper"] {{
  background: {P['surface']} !important;
  border: 1px solid {P['border']} !important;
  border-radius: 10px !important;
  box-shadow: {shadow} !important;
  padding: 4px 10px 10px 10px !important;
}}

.js-plotly-plot, .plot-container, .plotly {{
  width: 100% !important;
}}

.finding-row {{
  display: flex;
  gap: 14px;
  padding: 12px 14px;
  border-bottom: 1px solid {P['border']};
  background: {P['surface']};
  align-items: flex-start;
  border-left: 1px solid {P['border']};
  border-right: 1px solid {P['border']};
}}
.finding-row:first-child {{
  border-top-left-radius: 10px;
  border-top-right-radius: 10px;
  border-top: 1px solid {P['border']};
}}
.finding-row:last-child {{
  border-bottom-left-radius: 10px;
  border-bottom-right-radius: 10px;
}}
.f-num {{
  font-size: 11px;
  font-weight: 700;
  color: {P['gold']};
  letter-spacing: 0.06em;
  padding-top: 2px;
  font-variant-numeric: tabular-nums;
  flex-shrink: 0;
  width: 24px;
}}
.f-title {{
  font-size: 13.2px;
  font-weight: 600;
  color: {P['text']};
  margin-bottom: 2px;
}}
.f-body {{
  font-size: 12.4px;
  color: {P['text_muted']};
  line-height: 1.5;
}}

.road-card {{
  background: {P['surface']};
  border: 1px solid {P['border']};
  border-top: 2px solid {P['primary']};
  border-radius: 9px;
  padding: 15px 16px;
  height: 100%;
  box-shadow: {shadow};
}}
.road-phase {{
  font-size: 10.5px;
  font-weight: 700;
  letter-spacing: 0.1em;
  text-transform: uppercase;
  color: {P['gold']};
  margin-bottom: 4px;
}}
.road-title {{
  font-size: 14px;
  font-weight: 700;
  color: {P['text']};
  margin-bottom: 6px;
}}
.road-body {{
  font-size: 12.3px;
  color: {P['text_muted']};
  line-height: 1.55;
  margin-bottom: 10px;
}}
.road-kpi {{
  font-size: 11.2px;
  font-weight: 600;
  color: {P['primary']};
  background: {P['primary_soft']};
  display: inline-block;
  padding: 3px 8px;
  border-radius: 5px;
}}

.stTabs [data-baseweb="tab-list"] {{
  gap: 6px;
  border-bottom: 1px solid {P['border']};
  background: transparent;
}}
.stTabs [data-baseweb="tab"] {{
  background: transparent !important;
  color: {P['text_muted']} !important;
  font-size: 13px !important;
  font-weight: 500 !important;
  padding: 8px 14px !important;
  border-bottom: 2px solid transparent !important;
  border-radius: 6px 6px 0 0 !important;
}}
.stTabs [data-baseweb="tab"] p,
.stTabs [data-baseweb="tab"] span {{
  color: inherit !important;
  -webkit-text-fill-color: inherit !important;
}}
.stTabs [data-baseweb="tab"]:hover {{
  background: {P['tab_hover']} !important;
  color: {P['text']} !important;
}}
.stTabs [aria-selected="true"] {{
  color: {P['primary']} !important;
  font-weight: 600 !important;
  border-bottom: 2px solid {P['primary']} !important;
}}

.stDownloadButton > button, .stButton > button {{
  background: {P['surface']} !important;
  color: {P['primary']} !important;
  border: 1px solid {P['border_strong']} !important;
  border-radius: 7px !important;
  font-size: 12.5px !important;
  font-weight: 600 !important;
  padding: 7px 14px !important;
  transition: all 0.15s ease !important;
}}
.stDownloadButton > button p,
.stDownloadButton > button span,
.stButton > button p,
.stButton > button span {{
  color: inherit !important;
  -webkit-text-fill-color: inherit !important;
}}
.stDownloadButton > button:hover, .stButton > button:hover {{
  background: {P['primary']} !important;
  color: {active_fg} !important;
  border-color: {P['primary']} !important;
}}

[data-testid="stWidgetLabel"] p,
[data-testid="stWidgetLabel"] label,
.stSelectbox label p,
.stSlider label p,
.stToggle label p,
.stToggle span {{
  font-size: 12.5px !important;
  font-weight: 600 !important;
  color: {P['text']} !important;
  -webkit-text-fill-color: {P['text']} !important;
}}
[data-testid="stCaptionContainer"],
[data-testid="stCaptionContainer"] p,
.stCaption p {{
  color: {P['text_muted']} !important;
  -webkit-text-fill-color: {P['text_muted']} !important;
}}
.stSlider [data-testid="stTickBarMin"],
.stSlider [data-testid="stTickBarMax"],
.stSlider [data-testid="stThumbValue"] {{
  color: {P['text_muted']} !important;
  -webkit-text-fill-color: {P['text_muted']} !important;
}}

div[data-baseweb="select"],
div[data-baseweb="select"] > div,
div[data-baseweb="select"] > div > div,
div[data-baseweb="select"] [class*="control"],
div[data-baseweb="select"] [class*="ValueContainer"] {{
  background-color: {P['surface']} !important;
  border-color: {P['border_strong']} !important;
  color: {P['text']} !important;
  -webkit-text-fill-color: {P['text']} !important;
}}
div[data-baseweb="select"] > div {{
  border-radius: 7px !important;
  border-width: 1px !important;
  border-style: solid !important;
}}
div[data-baseweb="select"] > div:focus-within {{
  border-color: {P['primary']} !important;
  box-shadow: 0 0 0 1px {P['primary']} !important;
}}
div[data-baseweb="select"] input,
div[data-baseweb="select"] span,
div[data-baseweb="select"] div {{
  color: {P['text']} !important;
  -webkit-text-fill-color: {P['text']} !important;
  caret-color: {P['text']} !important;
}}
div[data-baseweb="select"] svg {{
  fill: {P['text_muted']} !important;
  color: {P['text_muted']} !important;
  background-color: transparent !important;
}}

div[data-baseweb="popover"],
div[data-baseweb="popover"] > div,
div[data-baseweb="menu"],
ul[role="listbox"],
ul[data-baseweb="menu"] {{
  background-color: {P['surface']} !important;
  border: 1px solid {P['border_strong']} !important;
  color: {P['text']} !important;
}}
li[role="option"],
li[role="option"] div,
li[role="option"] span {{
  background-color: {P['surface']} !important;
  color: {P['text']} !important;
  -webkit-text-fill-color: {P['text']} !important;
}}
li[role="option"]:hover,
li[role="option"][aria-selected="true"],
li[role="option"]:hover *,
li[role="option"][aria-selected="true"] * {{
  background-color: {P['primary_soft']} !important;
  color: {P['primary']} !important;
  -webkit-text-fill-color: {P['primary']} !important;
}}

[data-testid="stAlert"],
[data-testid="stAlert"] p {{
  color: {P['text']} !important;
  background-color: {P['surface_alt']} !important;
  border-color: {P['border_strong']} !important;
}}

.tbl-wrap {{
  width: 100%;
  overflow: auto;
  border: 1px solid {P['border']};
  border-radius: 9px;
  background: {P['surface']};
  box-shadow: {shadow};
}}
table.fb-tbl {{
  width: 100%;
  border-collapse: collapse;
  font-size: 12.5px;
  font-variant-numeric: tabular-nums;
}}
table.fb-tbl thead th {{
  position: sticky;
  top: 0;
  z-index: 2;
  background: {P['surface_alt']};
  color: {P['text']};
  font-weight: 600;
  padding: 10px 12px;
  border-bottom: 1px solid {P['border_strong']};
  white-space: nowrap;
}}
table.fb-tbl tbody td {{
  background: {P['surface']};
  color: {P['text']};
  padding: 8px 12px;
  border-bottom: 1px solid {P['border']};
  white-space: nowrap;
}}
table.fb-tbl tbody tr:last-child td {{
  border-bottom: none;
}}
table.fb-tbl tbody tr:hover td {{
  background: {P['primary_soft']};
}}
table.fb-tbl.wrap-cells tbody td {{
  white-space: normal;
  min-width: 120px;
}}
</style>
""",
        unsafe_allow_html=True,
    )


def find_workbook() -> Path:
    base_dir = Path(__file__).resolve().parent
    search_dirs = [base_dir, Path(".")]
    names = ["app_data.xlsx", "FruitBlend24_Intern_working_3.xlsx"]
    for folder in search_dirs:
        for name in names:
            candidate = folder / name
            if candidate.exists():
                return candidate
    for folder in search_dirs:
        for p in sorted(folder.glob("*.xlsx")):
            if not p.name.startswith("~$"):
                return p
    raise FileNotFoundError(
        "Workbook not found. Place FruitBlend24_Intern_working_3.xlsx or app_data.xlsx next to app.py."
    )


def _slice_block(grid, header_row: int, start_row: int, end_row: int, max_col: int) -> pd.DataFrame:
    def row_vals(r_1based):
        if r_1based - 1 >= len(grid):
            return [None] * max_col
        row = list(grid[r_1based - 1][:max_col])
        return row + [None] * (max_col - len(row))

    headers = row_vals(header_row)
    rows = [row_vals(r) for r in range(start_row, end_row + 1)]
    return pd.DataFrame(rows, columns=headers)


@st.cache_data(show_spinner=False)
def load_all_data(path_str: str):
    wb = openpyxl.load_workbook(path_str, read_only=True, data_only=True)

    def read_grid(name, max_r, max_c):
        ws = wb[name]
        return list(ws.iter_rows(min_row=1, max_row=max_r, max_col=max_c, values_only=True))

    g_mp = read_grid("Monthly_PnL", 20, 14)
    g_ks = read_grid("Kitchen_SKU_PnL", 45, 13)
    g_dp = read_grid("Demand_Pricing_Promo", 115, 14)
    g_iv = read_grid("Inventory_Forecast_3M", 135, 15)

    monthly_pnl = _slice_block(g_mp, 3, 4, 15, 14)
    monthly_pnl["month"] = pd.to_datetime(monthly_pnl["month"])
    monthly_pnl["month_lbl"] = monthly_pnl["month"].dt.strftime("%b '%y")
    for col in monthly_pnl.columns:
        if col not in ("month", "month_lbl"):
            monthly_pnl[col] = pd.to_numeric(monthly_pnl[col], errors="coerce")

    kitchen_pnl = _slice_block(g_ks, 3, 4, 7, 13)
    sku_pnl = _slice_block(g_ks, 11, 12, 16, 11)
    kitchen_be = _slice_block(g_ks, 20, 21, 24, 6)
    sku_6m = _slice_block(g_ks, 27, 28, 32, 7)
    gp_matrix = _slice_block(g_ks, 36, 37, 40, 6)

    dow_df = _slice_block(g_dp, 3, 4, 10, 8)
    hourly_df = _slice_block(g_dp, 14, 15, 38, 5)
    unit_aug_df = _slice_block(g_dp, 42, 43, 47, 14)
    promo_df = _slice_block(g_dp, 51, 52, 55, 9)
    platform_df = _slice_block(g_dp, 60, 61, 62, 7)
    wkday_wkend_df = _slice_block(g_dp, 66, 67, 70, 4)
    late_night_df = _slice_block(g_dp, 74, 75, 78, 5)
    cm_sku_promo = _slice_block(g_dp, 89, 90, 94, 5)
    cm_plat_promo = _slice_block(g_dp, 98, 99, 100, 5)
    be_lift_df = _slice_block(g_dp, 104, 105, 107, 4)

    waste_rate_df = _slice_block(g_iv, 3, 4, 7, 7)
    waste_cost_df = _slice_block(g_iv, 11, 12, 15, 7)
    par_df = _slice_block(g_iv, 19, 20, 39, 15)
    plan_assump_df = _slice_block(g_iv, 43, 44, 48, 10)
    ladprao_share = float(g_iv[50][1])
    plan_compare = _slice_block(g_iv, 104, 105, 114, 5)
    sens_planb = _slice_block(g_iv, 117, 118, 122, 5)
    sens_plana = _slice_block(g_iv, 125, 126, 130, 5)

    weekly_fc = None
    if "weekly_fruit_cost" in wb.sheetnames:
        ws_fc = wb["weekly_fruit_cost"]
        fc_rows = list(ws_fc.iter_rows(min_row=1, max_col=3, values_only=True))
        weekly_fc = pd.DataFrame(fc_rows[1:], columns=fc_rows[0])
        weekly_fc["week_start"] = pd.to_datetime(weekly_fc["week_start"])
        weekly_fc["fruit_cost_per_cup_thb"] = pd.to_numeric(
            weekly_fc["fruit_cost_per_cup_thb"], errors="coerce"
        )

    cleaning_log = None
    if "Cleaning_Log" in wb.sheetnames:
        ws_cl = wb["Cleaning_Log"]
        cl_rows = list(ws_cl.iter_rows(min_row=1, max_row=20, max_col=7, values_only=True))
        cl_rows = [r for r in cl_rows if any(v is not None for v in r)]
        if len(cl_rows) > 1:
            cleaning_log = pd.DataFrame(cl_rows[1:], columns=cl_rows[0])

    wb.close()

    for df, skip_cols in [
        (kitchen_pnl, {"kitchen"}),
        (sku_pnl, {"SKU"}),
        (kitchen_be, {"kitchen"}),
        (sku_6m, {"SKU"}),
        (gp_matrix, {"kitchen"}),
        (dow_df, {"day_name"}),
        (hourly_df, set()),
        (unit_aug_df, {"SKU"}),
        (promo_df, {"base_code", "promo_name"}),
        (platform_df, {"platform_code"}),
        (wkday_wkend_df, {"kitchen"}),
        (late_night_df, {"kitchen"}),
        (cm_sku_promo, {"SKU"}),
        (cm_plat_promo, {"platform_code"}),
        (be_lift_df, {"base_code"}),
        (waste_rate_df, {"Kitchen"}),
        (waste_cost_df, {"Kitchen"}),
        (par_df, {"Kitchen", "SKU"}),
        (plan_assump_df, {"SKU"}),
        (plan_compare, {"Metric"}),
        (sens_planb, set()),
        (sens_plana, set()),
    ]:
        for c in df.columns:
            if c not in skip_cols:
                df[c] = pd.to_numeric(df[c], errors="coerce")

    return {
        "monthly_pnl": monthly_pnl,
        "kitchen_pnl": kitchen_pnl,
        "sku_pnl": sku_pnl,
        "kitchen_be": kitchen_be,
        "sku_6m": sku_6m,
        "gp_matrix": gp_matrix,
        "dow_df": dow_df,
        "hourly_df": hourly_df,
        "unit_aug_df": unit_aug_df,
        "promo_df": promo_df,
        "platform_df": platform_df,
        "wkday_wkend_df": wkday_wkend_df,
        "late_night_df": late_night_df,
        "cm_sku_promo": cm_sku_promo,
        "cm_plat_promo": cm_plat_promo,
        "be_lift_df": be_lift_df,
        "waste_rate_df": waste_rate_df,
        "waste_cost_df": waste_cost_df,
        "par_df": par_df,
        "plan_assump_df": plan_assump_df,
        "ladprao_share": ladprao_share,
        "plan_compare": plan_compare,
        "sens_planb": sens_planb,
        "sens_plana": sens_plana,
        "weekly_fc": weekly_fc,
        "cleaning_log": cleaning_log,
    }


def page_header(eye: str, title: str, subtitle: str, period: str):
    st.markdown(
        f'<div class="page-hdr">'
        f'<div><div class="page-eye">{eye}</div>'
        f'<h1 class="page-title">{title}</h1>'
        f'<p class="page-sub">{subtitle}</p></div>'
        f'<div class="period-pill">{period}</div>'
        f'</div>',
        unsafe_allow_html=True,
    )


def kpi_card(label: str, value: str, badge_text: str, tone: str = "neu"):
    st.markdown(
        f'<div class="kpi-card">'
        f'<div class="kpi-lbl">{label}</div>'
        f'<div class="kpi-val">{value}</div>'
        f'<span class="kpi-pill pill-{tone}">{badge_text}</span>'
        f'</div>',
        unsafe_allow_html=True,
    )


def section_label(text: str):
    st.markdown(f'<div class="sec-hdr">{text}</div>', unsafe_allow_html=True)


def chart_card_header(title: str, subtitle: str):
    st.markdown(
        f'<div class="chart-head">'
        f'<div class="chart-title">{title}</div>'
        f'<div class="chart-sub">{subtitle}</div>'
        f'</div>',
        unsafe_allow_html=True,
    )


def render_table(df: pd.DataFrame, col_specs=None, max_height: int = 440, wrap: bool = False):
    if col_specs is None:
        col_specs = [(c, str(c), "text", "left") for c in df.columns]
    headers = "".join(
        f'<th style="text-align:{align};">{html.escape(title)}</th>'
        for _, title, _, align in col_specs
    )
    body_rows = []
    for _, row in df.iterrows():
        cells = []
        for col, _, fmt, align in col_specs:
            val = row[col]
            if pd.isna(val):
                txt = "-"
            elif fmt == "text":
                txt = html.escape(str(val))
            else:
                try:
                    txt = html.escape(fmt.format(float(val)))
                except (TypeError, ValueError):
                    txt = html.escape(str(val))
            cells.append(f'<td style="text-align:{align};">{txt}</td>')
        body_rows.append("<tr>" + "".join(cells) + "</tr>")
    cls = "fb-tbl wrap-cells" if wrap else "fb-tbl"
    st.markdown(
        f'<div class="tbl-wrap" style="max-height:{max_height}px;">'
        f'<table class="{cls}">'
        f'<thead><tr>{headers}</tr></thead>'
        f'<tbody>{"".join(body_rows)}</tbody>'
        f'</table></div>',
        unsafe_allow_html=True,
    )


def theme_fig(
    fig: go.Figure,
    P: dict,
    height: int = 350,
    show_legend: bool = True,
    margin=None,
    x_tickangle: int = 0,
    horizontal: bool = False,
    is_heatmap: bool = False,
) -> go.Figure:
    if margin is None:
        if is_heatmap:
            margin = dict(l=102, r=24, t=26, b=62, pad=6)
        else:
            margin = dict(l=68, r=28, t=50 if show_legend else 26, b=60, pad=4)

    fig.update_layout(
        height=height,
        margin=margin,
        autosize=True,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(
            family="Plus Jakarta Sans, Noto Sans Thai, sans-serif",
            color=P["text_muted"],
            size=11.5,
        ),
        showlegend=show_legend,
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.03,
            xanchor="left",
            x=0,
            font=dict(size=11, color=P["text_muted"]),
            bgcolor="rgba(0,0,0,0)",
        ),
        hoverlabel=dict(
            bgcolor=P["hover_bg"],
            bordercolor=P["border_strong"],
            font=dict(
                color=P["text"],
                size=12,
                family="Plus Jakarta Sans, Noto Sans Thai, sans-serif",
            ),
        ),
    )

    if is_heatmap:
        fig.update_xaxes(
            automargin=True,
            showgrid=False,
            showline=False,
            tickfont=dict(color=P["text_muted"], size=11),
            tickangle=x_tickangle,
            zeroline=False,
            side="bottom",
        )
        fig.update_yaxes(
            automargin=True,
            showgrid=False,
            showline=False,
            tickfont=dict(color=P["text_muted"], size=11),
            zeroline=False,
            autorange="reversed",
        )
    elif horizontal:
        fig.update_xaxes(
            automargin=True,
            showgrid=True,
            gridcolor=P["grid"],
            gridwidth=1,
            griddash="dot",
            showline=False,
            tickfont=dict(color=P["text_muted"], size=11),
            zeroline=True,
            zerolinecolor=P["border_strong"],
            zerolinewidth=1,
            title_standoff=10,
        )
        fig.update_yaxes(
            automargin=True,
            showgrid=False,
            showline=True,
            linecolor=P["border"],
            tickfont=dict(color=P["text_muted"], size=11),
            zeroline=False,
            title_standoff=10,
        )
    else:
        fig.update_xaxes(
            automargin=True,
            showgrid=False,
            showline=True,
            linecolor=P["border"],
            tickfont=dict(color=P["text_muted"], size=11),
            tickangle=x_tickangle,
            zeroline=False,
            title_standoff=10,
        )
        fig.update_yaxes(
            automargin=True,
            showgrid=True,
            gridcolor=P["grid"],
            gridwidth=1,
            griddash="dot",
            showline=False,
            tickfont=dict(color=P["text_muted"], size=11),
            zeroline=True,
            zerolinecolor=P["border_strong"],
            zerolinewidth=1,
            title_standoff=10,
        )
    return fig


def render_chart(fig: go.Figure):
    st.plotly_chart(fig, use_container_width=True, theme=None, config={"displayModeBar": False})


def diverging_colorscale(P: dict):
    return [
        [0.0, P["hm_neg"]],
        [0.5, P["hm_mid"]],
        [1.0, P["hm_pos"]],
    ]


def to_csv_bytes(df: pd.DataFrame) -> bytes:
    buf = io.StringIO()
    df.to_csv(buf, index=False, encoding="utf-8-sig")
    return buf.getvalue().encode("utf-8-sig")


def fmt_k(v: float) -> str:
    sign = "+" if v > 0 else ""
    if abs(v) >= 1_000_000:
        return f"{sign}{v/1_000_000:,.2f}M"
    return f"{sign}{v/1_000:,.1f}K"


if "lang" not in st.session_state:
    st.session_state["lang"] = "th"
if "theme_mode" not in st.session_state:
    st.session_state["theme_mode"] = "light"

wb_path = find_workbook()
data = load_all_data(str(wb_path))

with st.sidebar:
    tr_preview = T[st.session_state["lang"]]
    st.markdown(
        f'<div class="sb-brand">'
        f'<div class="sb-mono">{BRAND_MONOGRAM}</div>'
        f'<div><div class="sb-title">{BRAND_NAME}</div>'
        f'<div class="sb-sub">{tr_preview["brand_sub"]}</div></div>'
        f'</div>',
        unsafe_allow_html=True,
    )

    st.markdown(f'<div class="sb-section">{tr_preview["nav_hdr"]}</div>', unsafe_allow_html=True)
    nav_idx = st.radio(
        "nav_menu",
        options=list(range(len(tr_preview["nav"]))),
        format_func=lambda i: tr_preview["nav"][i],
        label_visibility="collapsed",
        key="nav_idx",
    )

    st.markdown("---")
    st.markdown(f'<div class="sb-section">{tr_preview["pref_hdr"]}</div>', unsafe_allow_html=True)

    st.caption(tr_preview["lang_label"])
    lang_choice = st.radio(
        "lang_switch",
        options=["th", "en"],
        format_func=lambda x: "ไทย" if x == "th" else "EN",
        horizontal=True,
        label_visibility="collapsed",
        index=0 if st.session_state["lang"] == "th" else 1,
    )
    if lang_choice != st.session_state["lang"]:
        st.session_state["lang"] = lang_choice
        st.rerun()

    st.caption(tr_preview["theme_label"])
    theme_choice = st.radio(
        "theme_switch",
        options=["light", "dark"],
        format_func=lambda x: (
            T[st.session_state["lang"]]["light_opt"]
            if x == "light"
            else T[st.session_state["lang"]]["dark_opt"]
        ),
        horizontal=True,
        label_visibility="collapsed",
        index=0 if st.session_state["theme_mode"] == "light" else 1,
    )
    if theme_choice != st.session_state["theme_mode"]:
        st.session_state["theme_mode"] = theme_choice
        st.rerun()

    tr = T[st.session_state["lang"]]
    P = THEMES[st.session_state["theme_mode"]]
    is_dark = st.session_state["theme_mode"] == "dark"

    st.markdown(
        f'<div class="sb-meta">'
        f'<strong>{tr["meta_prepared"]}:</strong> {PREPARED_BY}<br/>'
        f'{AUTHOR_ROLE}<br/>'
        f'<strong>{tr["meta_source"]}:</strong> {wb_path.name}'
        f'</div>',
        unsafe_allow_html=True,
    )

inject_theme_css(P, is_dark)
lang = st.session_state["lang"]

mp = data["monthly_pnl"]
pc = data["plan_compare"]
total_rev = float(mp["gross_revenue_thb"].sum())
total_gp = float(mp["gross_profit_thb"].sum())
total_op = float(mp["operating_profit_thb"].sum())
gp_margin = total_gp / total_rev * 100.0
planb_op_val = float(pc.loc[pc["Metric"] == "Operating_Profit", "Plan_B"].iloc[0])
plana_op_val = float(pc.loc[pc["Metric"] == "Operating_Profit", "Plan_A"].iloc[0])
base_op_val = float(pc.loc[pc["Metric"] == "Operating_Profit", "Baseline"].iloc[0])


if nav_idx == 0:
    page_header(tr["p1_eye"], tr["p1_title"], tr["p1_sub"], tr["period"])

    k1, k2, k3, k4 = st.columns(4)
    with k1:
        kpi_card(tr["p1_k1_lbl"], f"{total_rev/1e6:,.2f}M", tr["p1_k1_sub"], "neu")
    with k2:
        kpi_card(tr["p1_k2_lbl"], f"{total_gp/1e6:,.2f}M  ·  {gp_margin:.1f}%", tr["p1_k2_sub"], "gold")
    with k3:
        kpi_card(tr["p1_k3_lbl"], f"{total_op:,.0f}", tr["p1_k3_sub"], "neg")
    with k4:
        kpi_card(tr["p1_k4_lbl"], f"+{planb_op_val:,.0f}", tr["p1_k4_sub"], "pos")

    st.markdown("<div style='height:14px'></div>", unsafe_allow_html=True)

    c_left, c_right = st.columns([1.22, 1.0])
    with c_left:
        with st.container(border=True):
            chart_card_header(tr["p1_c1_t"], tr["p1_c1_s"])
            bar_colors = [
                P["primary"] if r >= b else P["slate_light"]
                for r, b in zip(mp["gross_revenue_thb"], mp["budget_revenue_thb"])
            ]
            fig = go.Figure()
            fig.add_trace(
                go.Bar(
                    x=mp["month_lbl"],
                    y=mp["gross_revenue_thb"] / 1e6,
                    name=tr["rev_lbl"],
                    marker=dict(color=bar_colors, cornerradius=3),
                    text=[f"{v/1e6:.2f}M" for v in mp["gross_revenue_thb"]],
                    textposition="outside",
                    textfont=dict(size=10, color=P["text_muted"]),
                    hovertemplate="%{x}: <b>%{y:.2f}M THB</b><extra></extra>",
                )
            )
            fig.add_trace(
                go.Scatter(
                    x=mp["month_lbl"],
                    y=mp["budget_revenue_thb"] / 1e6,
                    mode="lines",
                    name=tr["bud_lbl"],
                    line=dict(color=P["gold"], width=2, dash="dash"),
                    hovertemplate="%{x}: %{y:.2f}M THB<extra></extra>",
                )
            )
            fig.update_yaxes(title="", ticksuffix="M", range=[0, 4.95])
            render_chart(
                theme_fig(
                    fig,
                    P,
                    height=360,
                    x_tickangle=-35,
                    margin=dict(l=60, r=24, t=52, b=66, pad=4),
                )
            )

    with c_right:
        with st.container(border=True):
            chart_card_header(tr["p1_c2_t"], tr["p1_c2_s"])
            d_a = plana_op_val - base_op_val
            d_b = planb_op_val - plana_op_val
            fig_wf = go.Figure(
                go.Waterfall(
                    orientation="v",
                    measure=["absolute", "relative", "relative", "total"],
                    x=[tr["wf_base"], tr["wf_a"], tr["wf_b"], tr["wf_final"]],
                    y=[base_op_val, d_a, d_b, planb_op_val],
                    text=[fmt_k(base_op_val), fmt_k(d_a), fmt_k(d_b), fmt_k(planb_op_val)],
                    textposition="outside",
                    textfont=dict(size=11, color=P["text"]),
                    connector=dict(line=dict(color=P["border_strong"], width=1, dash="dot")),
                    increasing=dict(marker=dict(color=P["primary"])),
                    decreasing=dict(marker=dict(color=P["neg"])),
                    totals=dict(marker=dict(color=P["gold"])),
                    hovertemplate="%{x}<br><b>%{y:,.0f} THB</b><extra></extra>",
                )
            )
            fig_wf.update_yaxes(range=[-940_000, 360_000], tickformat=",.0f")
            render_chart(
                theme_fig(
                    fig_wf,
                    P,
                    height=360,
                    show_legend=False,
                    margin=dict(l=78, r=24, t=28, b=68, pad=4),
                )
            )

    section_label(tr["findings_hdr"])
    rows_html = "".join(
        f'<div class="finding-row">'
        f'<div class="f-num">{num}</div>'
        f'<div><div class="f-title">{ft}</div><div class="f-body">{fb}</div></div>'
        f'</div>'
        for num, ft, fb in tr["findings"]
    )
    st.markdown(rows_html, unsafe_allow_html=True)

    section_label(tr["roadmap_hdr"])
    r_cols = st.columns(3)
    for col, (phase, rtitle, rbody, rkpi) in zip(r_cols, tr["roadmap"]):
        with col:
            st.markdown(
                f'<div class="road-card">'
                f'<div class="road-phase">{phase}</div>'
                f'<div class="road-title">{rtitle}</div>'
                f'<div class="road-body">{rbody}</div>'
                f'<div class="road-kpi">{rkpi}</div>'
                f'</div>',
                unsafe_allow_html=True,
            )

    st.markdown("<div style='height:14px'></div>", unsafe_allow_html=True)
    st.download_button(
        label=tr["dl_exec_btn"],
        data=to_csv_bytes(pc),
        file_name="FruitBlend24_3Plan_Executive_Summary.csv",
        mime="text/csv",
    )


elif nav_idx == 1:
    page_header(tr["p2_eye"], tr["p2_title"], tr["p2_sub"], tr["period"])

    k_cols = st.columns(4)
    tones = ["neu", "neg", "gold", "pos"]
    for col, (lbl, val, sub), tone in zip(
        k_cols, [tr["p2_k1"], tr["p2_k2"], tr["p2_k3"], tr["p2_k4"]], tones
    ):
        with col:
            kpi_card(lbl, val, sub, tone)

    st.markdown("<div style='height:14px'></div>", unsafe_allow_html=True)

    c1, c2 = st.columns(2)
    with c1:
        with st.container(border=True):
            chart_card_header(tr["op_t"], tr["op_s"])
            op_colors = [P["primary"] if v >= 0 else P["neg"] for v in mp["operating_profit_thb"]]
            fig_op = go.Figure(
                go.Bar(
                    x=mp["month_lbl"],
                    y=mp["operating_profit_thb"],
                    marker=dict(color=op_colors, cornerradius=3),
                    text=[f"{v/1000:+.0f}K" for v in mp["operating_profit_thb"]],
                    textposition="outside",
                    textfont=dict(size=9.5, color=P["text_muted"]),
                    hovertemplate="%{x}: <b>%{y:,.0f} THB</b><extra></extra>",
                )
            )
            fig_op.update_yaxes(range=[-360_000, 460_000], tickformat=",.0f")
            render_chart(
                theme_fig(
                    fig_op,
                    P,
                    height=345,
                    show_legend=False,
                    x_tickangle=-35,
                    margin=dict(l=76, r=24, t=28, b=66, pad=4),
                )
            )

    with c2:
        with st.container(border=True):
            chart_card_header(tr["gpm_t"], tr["gpm_s"])
            fig_gm = go.Figure(
                go.Scatter(
                    x=mp["month_lbl"],
                    y=mp["gp_margin_pct"] * 100.0,
                    mode="lines+markers+text",
                    line=dict(color=P["primary"], width=2.4),
                    marker=dict(size=7, color=P["primary"], line=dict(width=1.5, color=P["surface"])),
                    text=[f"{v*100:.1f}%" for v in mp["gp_margin_pct"]],
                    textposition="top center",
                    textfont=dict(size=9.5, color=P["text_muted"]),
                    hovertemplate="%{x}: <b>%{y:.2f}%</b><extra></extra>",
                )
            )
            fig_gm.add_hline(
                y=24.5,
                line_dash="dot",
                line_color=P["gold"],
                line_width=1.4,
                annotation_text="Avg 24.5%",
                annotation_font_color=P["gold"],
                annotation_font_size=10,
            )
            fig_gm.update_yaxes(range=[15, 31], ticksuffix="%")
            render_chart(
                theme_fig(
                    fig_gm,
                    P,
                    height=345,
                    show_legend=False,
                    x_tickangle=-35,
                    margin=dict(l=58, r=42, t=28, b=66, pad=4),
                )
            )

    st.markdown("<div style='height:12px'></div>", unsafe_allow_html=True)

    c3, c4 = st.columns([1.05, 1.0])
    with c3:
        with st.container(border=True):
            chart_card_header(tr["cost_t"], tr["cost_s"])
            cost_cols = ["commission_thb", "fruit_cost_thb", "packaging_cost_thb", "labor_cost_thb", "waste_cost_thb"]
            cost_pal = [P["primary"], P["gold"], P["primary_tint"], P["slate"], P["neg"]]
            fig_cost = go.Figure()
            for col_name, lbl, color in zip(cost_cols, tr["cost_labels"], cost_pal):
                fig_cost.add_trace(
                    go.Bar(
                        x=mp["month_lbl"],
                        y=mp[col_name] / 1e6,
                        name=lbl,
                        marker_color=color,
                        hovertemplate=f"{lbl}: <b>%{{y:.2f}}M THB</b><extra></extra>",
                    )
                )
            fig_cost.update_layout(barmode="stack")
            fig_cost.update_yaxes(ticksuffix="M")
            render_chart(
                theme_fig(
                    fig_cost,
                    P,
                    height=360,
                    x_tickangle=-35,
                    margin=dict(l=58, r=24, t=58, b=66, pad=4),
                )
            )

    with c4:
        if data["weekly_fc"] is not None:
            with st.container(border=True):
                chart_card_header(tr["fc_t"], tr["fc_s"])
                wfc = data["weekly_fc"]
                sku_colors = {
                    "MixedBerryPremium": P["neg"],
                    "PassionFruit": P["gold"],
                    "Pineapple": P["primary_tint"],
                    "Guava": P["primary"],
                    "Watermelon": P["slate"],
                }
                fig_fc = go.Figure()
                for sku_key in ["MixedBerryPremium", "PassionFruit", "Pineapple", "Guava", "Watermelon"]:
                    sub = wfc[wfc["sku"] == sku_key].sort_values("week_start")
                    lw = 2.4 if sku_key in ("MixedBerryPremium", "PassionFruit") else 1.5
                    fig_fc.add_trace(
                        go.Scatter(
                            x=sub["week_start"],
                            y=sub["fruit_cost_per_cup_thb"],
                            mode="lines",
                            name=SKU_SHORT[sku_key],
                            line=dict(color=sku_colors[sku_key], width=lw),
                            hovertemplate=f"{SKU_SHORT[sku_key]}: <b>%{{y:.2f}} THB</b><extra></extra>",
                        )
                    )
                fig_fc.update_yaxes(title="", range=[0, 62])
                render_chart(
                    theme_fig(
                        fig_fc,
                        P,
                        height=360,
                        margin=dict(l=56, r=24, t=58, b=58, pad=4),
                    )
                )

    section_label(tr["pnl_hdr"])
    mp_disp = mp[
        [
            "month_lbl",
            "units_sold",
            "gross_revenue_thb",
            "commission_thb",
            "fruit_cost_thb",
            "waste_cost_thb",
            "gross_profit_thb",
            "gp_margin_pct",
            "operating_profit_thb",
            "budget_revenue_thb",
        ]
    ].copy()
    mp_disp["gp_margin_pct"] = mp_disp["gp_margin_pct"] * 100.0
    render_table(
        mp_disp,
        col_specs=[
            ("month_lbl", "Month", "text", "left"),
            ("units_sold", "Units", "{:,.0f}", "right"),
            ("gross_revenue_thb", "Revenue (THB)", "{:,.0f}", "right"),
            ("commission_thb", "Commission", "{:,.0f}", "right"),
            ("fruit_cost_thb", "Fruit COGS", "{:,.0f}", "right"),
            ("waste_cost_thb", "Waste", "{:,.0f}", "right"),
            ("gross_profit_thb", "Gross Profit", "{:,.0f}", "right"),
            ("gp_margin_pct", "GP %", "{:.1f}%", "right"),
            ("operating_profit_thb", "Operating Profit", "{:,.0f}", "right"),
            ("budget_revenue_thb", "Budget Rev", "{:,.0f}", "right"),
        ],
    )


elif nav_idx == 2:
    page_header(tr["p3_eye"], tr["p3_title"], tr["p3_sub"], tr["period"])

    kbe = data["kitchen_be"].copy()
    kbe["label"] = kbe["kitchen"].map(BRANCH_LABELS)
    kbe = kbe.sort_values("act_rev_mo", ascending=True)

    c1, c2 = st.columns([1.0, 1.1])
    with c1:
        with st.container(border=True):
            chart_card_header(tr["be_t"], tr["be_s"])
            fig_be = go.Figure()
            fig_be.add_trace(
                go.Bar(
                    y=kbe["label"],
                    x=kbe["be_rev_mo"],
                    name=tr["be_rev"],
                    orientation="h",
                    marker=dict(color=P["slate_light"], cornerradius=3),
                    hovertemplate="%{y} BE: <b>%{x:,.0f} THB</b><extra></extra>",
                )
            )
            act_colors = [P["primary"] if g >= 0 else P["neg"] for g in kbe["rev_gap_mo"]]
            fig_be.add_trace(
                go.Bar(
                    y=kbe["label"],
                    x=kbe["act_rev_mo"],
                    name=tr["act_rev"],
                    orientation="h",
                    marker=dict(color=act_colors, cornerradius=3),
                    hovertemplate="%{y} Actual: <b>%{x:,.0f} THB</b><extra></extra>",
                )
            )
            fig_be.update_layout(barmode="group")
            fig_be.update_xaxes(tickformat=",.0f")
            render_chart(
                theme_fig(
                    fig_be,
                    P,
                    height=355,
                    horizontal=True,
                    margin=dict(l=118, r=28, t=52, b=58, pad=4),
                )
            )

    with c2:
        with st.container(border=True):
            chart_card_header(tr["gp_hm_t"], tr["gp_hm_s"])
            gpm = data["gp_matrix"]
            skus_order = ["Watermelon", "Pineapple", "Guava", "PassionFruit", "MixedBerryPremium"]
            z_gp = gpm[skus_order].values
            txt_gp = [[f"{v/1000:,.0f}K" for v in row] for row in z_gp]
            fig_ghm = go.Figure(
                go.Heatmap(
                    z=z_gp,
                    x=[SKU_SHORT[s] for s in skus_order],
                    y=[BRANCH_LABELS[k] for k in gpm["kitchen"]],
                    text=txt_gp,
                    texttemplate="%{text}",
                    textfont=dict(size=11.5),
                    colorscale=diverging_colorscale(P),
                    zmid=0,
                    showscale=False,
                    hovertemplate="%{y} × %{x}<br>GP: <b>%{z:,.0f} THB</b><extra></extra>",
                )
            )
            render_chart(
                theme_fig(
                    fig_ghm,
                    P,
                    height=355,
                    show_legend=False,
                    is_heatmap=True,
                    margin=dict(l=118, r=22, t=26, b=62, pad=6),
                )
            )

    st.markdown("<div style='height:12px'></div>", unsafe_allow_html=True)

    c3, c4 = st.columns([1.0, 1.1])
    with c3:
        with st.container(border=True):
            chart_card_header(tr["sku6m_t"], tr["sku6m_s"])
            s6 = data["sku_6m"]
            fig_s6 = go.Figure()
            fig_s6.add_trace(
                go.Bar(
                    x=[SKU_SHORT[s] for s in s6["SKU"]],
                    y=s6["gp_6m"],
                    name=tr["gp_6m"],
                    marker=dict(color=[P["primary"] if v >= 0 else P["neg"] for v in s6["gp_6m"]], cornerradius=3),
                    hovertemplate="%{x} GP: <b>%{y:,.0f} THB</b><extra></extra>",
                )
            )
            fig_s6.add_trace(
                go.Bar(
                    x=[SKU_SHORT[s] for s in s6["SKU"]],
                    y=s6["waste_6m"],
                    name=tr["waste_6m"],
                    marker=dict(color=P["gold"], cornerradius=3),
                    hovertemplate="%{x} Waste: <b>%{y:,.0f} THB</b><extra></extra>",
                )
            )
            fig_s6.update_layout(barmode="group")
            fig_s6.update_yaxes(tickformat=",.0f")
            render_chart(
                theme_fig(
                    fig_s6,
                    P,
                    height=355,
                    x_tickangle=-18,
                    margin=dict(l=76, r=24, t=52, b=68, pad=4),
                )
            )

    with c4:
        with st.container(border=True):
            chart_card_header(tr["wr_hm_t"], tr["wr_hm_s"])
            wr = data["waste_rate_df"]
            z_wr = wr[skus_order].values * 100.0
            txt_wr = [[f"{v:.1f}%" for v in row] for row in z_wr]
            fig_wr = go.Figure(
                go.Heatmap(
                    z=z_wr,
                    x=[SKU_SHORT[s] for s in skus_order],
                    y=[BRANCH_LABELS[k] for k in wr["Kitchen"]],
                    text=txt_wr,
                    texttemplate="%{text}",
                    textfont=dict(size=11.5),
                    colorscale=[[0.0, P["hm_mid"]], [0.45, P["gold"]], [1.0, P["hm_neg"]]],
                    zmin=2,
                    zmax=30,
                    showscale=False,
                    hovertemplate="%{y} × %{x}<br>Waste Rate: <b>%{z:.2f}%</b><extra></extra>",
                )
            )
            render_chart(
                theme_fig(
                    fig_wr,
                    P,
                    height=355,
                    show_legend=False,
                    is_heatmap=True,
                    margin=dict(l=118, r=22, t=26, b=62, pad=6),
                )
            )

    section_label(tr["br_tbl"])
    kp_disp = data["kitchen_pnl"][
        [
            "kitchen",
            "units_sold",
            "gross_revenue_thb",
            "waste_cost_thb",
            "gross_profit_thb",
            "gp_margin_pct",
            "fixed_overhead_12m",
            "operating_profit_thb",
            "op_margin_pct",
        ]
    ].copy()
    kp_disp["kitchen"] = kp_disp["kitchen"].map(BRANCH_LABELS)
    kp_disp["gp_margin_pct"] *= 100.0
    kp_disp["op_margin_pct"] *= 100.0
    render_table(
        kp_disp,
        col_specs=[
            ("kitchen", "Kitchen", "text", "left"),
            ("units_sold", "Units", "{:,.0f}", "right"),
            ("gross_revenue_thb", "Revenue (THB)", "{:,.0f}", "right"),
            ("waste_cost_thb", "Waste (THB)", "{:,.0f}", "right"),
            ("gross_profit_thb", "Gross Profit", "{:,.0f}", "right"),
            ("gp_margin_pct", "GP %", "{:.1f}%", "right"),
            ("fixed_overhead_12m", "Fixed OH (12M)", "{:,.0f}", "right"),
            ("operating_profit_thb", "Operating Profit", "{:,.0f}", "right"),
            ("op_margin_pct", "OP %", "{:.1f}%", "right"),
        ],
    )

    section_label(tr["sku_tbl"])
    sp_disp = data["sku_pnl"][
        [
            "SKU",
            "units_sold",
            "gross_revenue_thb",
            "fruit_cost_thb",
            "waste_cost_thb",
            "gross_profit_thb",
            "gp_margin_pct",
            "gp_per_cup_thb",
        ]
    ].copy()
    sp_disp["SKU"] = sp_disp["SKU"].map(SKU_LABELS[lang])
    sp_disp["gp_margin_pct"] *= 100.0
    render_table(
        sp_disp,
        col_specs=[
            ("SKU", "SKU", "text", "left"),
            ("units_sold", "Units", "{:,.0f}", "right"),
            ("gross_revenue_thb", "Revenue (THB)", "{:,.0f}", "right"),
            ("fruit_cost_thb", "Fruit COGS", "{:,.0f}", "right"),
            ("waste_cost_thb", "Waste", "{:,.0f}", "right"),
            ("gross_profit_thb", "Gross Profit", "{:,.0f}", "right"),
            ("gp_margin_pct", "GP %", "{:.1f}%", "right"),
            ("gp_per_cup_thb", "GP / Cup", "{:.2f}", "right"),
        ],
    )


elif nav_idx == 3:
    page_header(tr["p4_eye"], tr["p4_title"], tr["p4_sub"], tr["period"])
    tab1, tab2, tab3 = st.tabs(tr["p4_tabs"])

    with tab1:
        with st.container(border=True):
            chart_card_header(tr["hr_t"], tr["hr_s"])
            hr = data["hourly_df"]
            hr_colors = [
                P["neg"] if h in (3, 4, 5) else (P["primary"] if h in (11, 12, 13, 21, 22, 23) else P["slate_light"])
                for h in hr["hour"]
            ]
            fig_hr = go.Figure(
                go.Bar(
                    x=[f"{int(h):02d}:00" for h in hr["hour"]],
                    y=hr["avg_units_per_day"],
                    marker=dict(color=hr_colors, cornerradius=3),
                    hovertemplate="%{x}: <b>%{y:.1f} cups/day</b><extra></extra>",
                )
            )
            fig_hr.add_vrect(x0="03:00", x1="05:00", fillcolor=P["neg_soft"], line_width=0, layer="below")
            render_chart(
                theme_fig(
                    fig_hr,
                    P,
                    height=345,
                    show_legend=False,
                    x_tickangle=-45,
                    margin=dict(l=58, r=24, t=26, b=68, pad=4),
                )
            )

        st.markdown("<div style='height:12px'></div>", unsafe_allow_html=True)
        c1, c2 = st.columns(2)
        with c1:
            with st.container(border=True):
                chart_card_header(tr["wdwe_t"], tr["wdwe_s"])
                ww = data["wkday_wkend_df"]
                fig_ww = go.Figure()
                fig_ww.add_trace(
                    go.Bar(
                        x=[BRANCH_LABELS[k] for k in ww["kitchen"]],
                        y=ww["weekday_avg"],
                        name=tr["wd_lbl"],
                        marker=dict(color=P["slate_light"], cornerradius=3),
                        text=[f"{v:.0f}" for v in ww["weekday_avg"]],
                        textposition="outside",
                        textfont=dict(size=10, color=P["text_muted"]),
                    )
                )
                fig_ww.add_trace(
                    go.Bar(
                        x=[BRANCH_LABELS[k] for k in ww["kitchen"]],
                        y=ww["weekend_avg"],
                        name=tr["we_lbl"],
                        marker=dict(color=P["primary"], cornerradius=3),
                        text=[f"{v:.0f} ({l*100:+.1f}%)" for v, l in zip(ww["weekend_avg"], ww["weekend_lift_pct"])],
                        textposition="outside",
                        textfont=dict(size=10, color=P["primary"]),
                    )
                )
                fig_ww.update_layout(barmode="group")
                fig_ww.update_yaxes(range=[0, 790])
                render_chart(
                    theme_fig(
                        fig_ww,
                        P,
                        height=355,
                        x_tickangle=-15,
                        margin=dict(l=58, r=24, t=52, b=66, pad=4),
                    )
                )

        with c2:
            with st.container(border=True):
                chart_card_header(tr["dow_t"], tr["dow_s"])
                dow = data["dow_df"]
                dow_colors = [
                    P["primary"] if d in ("Saturday", "Sunday") else (P["gold"] if d == "Tuesday" else P["slate_light"])
                    for d in dow["day_name"]
                ]
                fig_dow = go.Figure(
                    go.Bar(
                        x=[d[:3] for d in dow["day_name"]],
                        y=dow["avg_daily_units"],
                        marker=dict(color=dow_colors, cornerradius=3),
                        text=[f"{v:,.0f}" for v in dow["avg_daily_units"]],
                        textposition="outside",
                        textfont=dict(size=10, color=P["text_muted"]),
                        hovertemplate="%{x}: <b>%{y:,.0f} cups/day</b><extra></extra>",
                    )
                )
                fig_dow.update_yaxes(range=[1350, 2020])
                render_chart(
                    theme_fig(
                        fig_dow,
                        P,
                        height=355,
                        show_legend=False,
                        margin=dict(l=64, r=24, t=28, b=56, pad=4),
                    )
                )

        section_label(tr["ln_t"])
        st.caption(tr["ln_s"])
        ln_disp = data["late_night_df"].copy()
        ln_disp["kitchen"] = ln_disp["kitchen"].map(BRANCH_LABELS)
        render_table(
            ln_disp,
            col_specs=[
                ("kitchen", "Kitchen", "text", "left"),
                ("units_total", "Total Units (12M)", "{:,.0f}", "right"),
                ("units_per_night", "Cups / Night", "{:.2f}", "right"),
                ("cm_total_thb", "Total CM (THB)", "{:,.0f}", "right"),
                ("cm_per_night", "CM / Night (THB)", "{:.2f}", "right"),
            ],
        )

    with tab2:
        with st.container(border=True):
            chart_card_header(tr["ue_t"], tr["ue_s"])
            ue = data["unit_aug_df"]
            sku_names = [SKU_SHORT[s] for s in ue["SKU"]]
            ul = tr["ue_labels"]
            fig_ue = go.Figure()
            for col_c, name, clr in zip(
                ["comm_cup", "fruit_cup", "pkg_cup", "labor_cup", "waste_cup"],
                ul[:5],
                [P["primary"], P["gold"], P["primary_tint"], P["slate"], P["neg"]],
            ):
                fig_ue.add_trace(
                    go.Bar(
                        x=sku_names,
                        y=ue[col_c],
                        name=name,
                        marker_color=clr,
                        hovertemplate=f"{name}: <b>%{{y:.2f}} THB</b><extra></extra>",
                    )
                )
            fig_ue.add_trace(
                go.Scatter(
                    x=sku_names,
                    y=ue["realized_price"],
                    mode="markers+text",
                    name=ul[5],
                    marker=dict(symbol="line-ew-open", size=34, line=dict(width=3, color=P["text"])),
                    text=[f"{p:.1f} THB" for p in ue["realized_price"]],
                    textposition="top center",
                    textfont=dict(size=10.5, color=P["text"]),
                    hovertemplate=f"{ul[5]}: <b>%{{y:.2f}} THB</b><extra></extra>",
                )
            )
            fig_ue.update_layout(barmode="stack")
            fig_ue.update_yaxes(range=[0, 130])
            render_chart(
                theme_fig(
                    fig_ue,
                    P,
                    height=380,
                    margin=dict(l=62, r=28, t=56, b=62, pad=4),
                )
            )

        section_label(tr["ue_tbl"])
        pa = data["plan_assump_df"][["SKU", "New_List_Price", "Vol_Factor", "Waste_Cut_Pct", "Plan_GP_Cup"]].copy()
        ue_cmp = ue[["SKU", "list_price", "realized_price", "gp_cup", "breakeven_price"]].merge(
            pa, on="SKU", how="left"
        )
        ue_cmp["SKU"] = ue_cmp["SKU"].map(SKU_LABELS[lang])
        ue_cmp["Waste_Cut_Pct"] *= 100.0
        render_table(
            ue_cmp,
            col_specs=[
                ("SKU", "SKU", "text", "left"),
                ("list_price", "Aug List", "{:.0f}", "right"),
                ("realized_price", "Aug Realized", "{:.2f}", "right"),
                ("gp_cup", "Aug GP/Cup", "{:.2f}", "right"),
                ("breakeven_price", "Break-Even", "{:.2f}", "right"),
                ("New_List_Price", "Plan A List", "{:.0f}", "right"),
                ("Vol_Factor", "Vol Factor*", "{:.2f}", "right"),
                ("Waste_Cut_Pct", "Waste Cut %", "{:.0f}%", "right"),
                ("Plan_GP_Cup", "Plan A GP/Cup", "{:.2f}", "right"),
            ],
        )

    with tab3:
        c1, c2 = st.columns([0.9, 1.2])
        with c1:
            with st.container(border=True):
                chart_card_header(tr["plat_t"], tr["plat_s"])
                pf = data["platform_df"]
                p_names = ["Grab (24%)" if c == "GB" else "LINE MAN (30%)" for c in pf["platform_code"]]
                fig_pl = go.Figure(
                    go.Bar(
                        x=p_names,
                        y=pf["cm_per_cup"],
                        marker=dict(
                            color=[P["primary"] if c == "GB" else P["slate_light"] for c in pf["platform_code"]],
                            cornerradius=4,
                        ),
                        text=[f"{v:.2f} THB  ({m*100:.1f}%)" for v, m in zip(pf["cm_per_cup"], pf["cm_margin_pct"])],
                        textposition="outside",
                        textfont=dict(size=11, color=P["text"]),
                        width=0.5,
                    )
                )
                fig_pl.update_yaxes(range=[0, 21.5])
                render_chart(
                    theme_fig(
                        fig_pl,
                        P,
                        height=355,
                        show_legend=False,
                        margin=dict(l=58, r=24, t=28, b=56, pad=4),
                    )
                )

        with c2:
            with st.container(border=True):
                chart_card_header(tr["promo_hm_t"], tr["promo_hm_s"])
                csp = data["cm_sku_promo"]
                rc_cols = ["RC000", "RC101", "RC102", "RC103"]
                z_cm = csp[rc_cols].values
                txt_cm = [[f"{v:.2f}" for v in row] for row in z_cm]
                fig_chm = go.Figure(
                    go.Heatmap(
                        z=z_cm,
                        x=[PROMO_LABELS[lang][c].split("·")[0].strip() for c in rc_cols],
                        y=[SKU_SHORT[s] for s in csp["SKU"]],
                        text=txt_cm,
                        texttemplate="%{text}",
                        textfont=dict(size=11.5),
                        colorscale=diverging_colorscale(P),
                        zmid=0,
                        showscale=False,
                        hovertemplate="%{y} × %{x}<br>CM/Cup: <b>%{z:.2f} THB</b><extra></extra>",
                    )
                )
                render_chart(
                    theme_fig(
                        fig_chm,
                        P,
                        height=355,
                        show_legend=False,
                        is_heatmap=True,
                        margin=dict(l=112, r=22, t=26, b=58, pad=6),
                    )
                )

        st.markdown("<div style='height:12px'></div>", unsafe_allow_html=True)
        with st.container(border=True):
            chart_card_header(tr["be_lift_t"], tr["be_lift_s"])
            bl = data["be_lift_df"]
            fig_bl = go.Figure()
            for col_c, lbl, clr in [
                ("ALL", "All Channels", P["gold"]),
                ("GB", "Grab (24%)", P["primary"]),
                ("LM", "LINE MAN (30%)", P["slate"]),
            ]:
                fig_bl.add_trace(
                    go.Bar(
                        x=[PROMO_LABELS[lang][c] for c in bl["base_code"]],
                        y=bl[col_c] * 100.0,
                        name=lbl,
                        marker=dict(color=clr, cornerradius=3),
                        text=[f"+{v*100:.0f}%" for v in bl[col_c]],
                        textposition="outside",
                        textfont=dict(size=10, color=P["text_muted"]),
                    )
                )
            fig_bl.add_hline(
                y=15.7,
                line_dash="dash",
                line_color=P["neg"],
                line_width=1.6,
                annotation_text="RC103 Actual Lift (+15.7%)",
                annotation_font_color=P["neg"],
                annotation_font_size=10.5,
            )
            fig_bl.update_layout(barmode="group")
            fig_bl.update_yaxes(ticksuffix="%", range=[0, 152])
            render_chart(
                theme_fig(
                    fig_bl,
                    P,
                    height=360,
                    margin=dict(l=64, r=42, t=54, b=66, pad=4),
                )
            )


elif nav_idx == 4:
    page_header(tr["p5_eye"], tr["p5_title"], tr["p5_sub"], "Sep – Nov 2026 Forecast")

    plana_cm_base = float(pc.loc[pc["Metric"] == "Contribution_Margin", "Plan_A"].iloc[0])
    plana_waste_035 = float(pc.loc[pc["Metric"] == "Waste_Cost", "Plan_A"].iloc[0])
    plana_rev_base = float(pc.loc[pc["Metric"] == "Gross_Revenue", "Plan_A"].iloc[0])
    plana_waste_uncut = plana_waste_035 / (1.0 - 0.35)
    lad_share = data["ladprao_share"]

    with st.container(border=True):
        chart_card_header(tr["sim_hdr"], tr["sim_sub"])
        sc1, sc2, sc3, sc4 = st.columns([1.25, 1, 1, 1])
        with sc1:
            st.markdown("<div style='height:18px'></div>", unsafe_allow_html=True)
            do_consolidate = st.toggle(tr["sim_consolidate"], value=True)
        with sc2:
            vol_shock_pct = st.slider(tr["sim_shock"], min_value=-15, max_value=10, value=0, step=5)
        with sc3:
            ret_pct = st.slider(
                tr["sim_ret"], min_value=0, max_value=50, value=30, step=5, disabled=not do_consolidate
            )
        with sc4:
            wcut_pct = st.slider(tr["sim_wcut"], min_value=0, max_value=50, value=35, step=5)

    vol_keep = (1.0 - lad_share * (1.0 - ret_pct / 100.0)) if do_consolidate else 1.0
    vol_mult = (1.0 + vol_shock_pct / 100.0) * vol_keep
    sim_rev = plana_rev_base * vol_mult
    sim_cm = plana_cm_base * vol_mult
    sim_waste = plana_waste_uncut * (1.0 - wcut_pct / 100.0) * vol_mult
    sim_gp = sim_cm - sim_waste
    sim_oh = 1_590_000.0 if do_consolidate else 2_010_000.0
    sim_op = sim_gp - sim_oh

    st.markdown("<div style='height:12px'></div>", unsafe_allow_html=True)
    sk1, sk2, sk3, sk4 = st.columns(4)
    with sk1:
        kpi_card(
            tr["sim_op"],
            f"{sim_op:+,.0f}",
            f"{sim_op - base_op_val:+,.0f} vs. Baseline",
            "pos" if sim_op >= 0 else "neg",
        )
    with sk2:
        kpi_card(
            tr["sim_gp"],
            f"{sim_gp:,.0f}",
            f"GP Margin {sim_gp/sim_rev*100:.1f}%" if sim_rev > 0 else "0.0%",
            "gold",
        )
    with sk3:
        kpi_card(tr["sim_rev"], f"{sim_rev/1e6:,.2f}M", f"Fixed OH {sim_oh/1e6:,.2f}M", "neu")
    with sk4:
        base_waste_3m = float(pc.loc[pc["Metric"] == "Waste_Cost", "Baseline"].iloc[0])
        kpi_card(
            tr["sim_waste"],
            f"{sim_waste:,.0f}",
            f"{(sim_waste/base_waste_3m - 1)*100:+.1f}% vs. Baseline",
            "pos" if sim_waste < base_waste_3m else "neg",
        )

    st.markdown("<div style='height:14px'></div>", unsafe_allow_html=True)
    with st.container(border=True):
        chart_card_header(tr["cmp_t"], tr["cmp_s"])
        metrics_keep = ["Gross_Revenue", "Gross_Profit", "Waste_Cost", "Fixed_Overhead", "Operating_Profit"]
        pc_sub = pc[pc["Metric"].isin(metrics_keep)].set_index("Metric").loc[metrics_keep]
        m_labels = ["Revenue", "Gross Profit", "Waste Cost", "Fixed Overhead", "Operating Profit"]
        fig_cmp = go.Figure()
        for plan_col, lbl, clr in [
            ("Baseline", "Baseline (4 Kitchens)", P["slate_light"]),
            ("Plan_A", "Plan A (4 Kitchens)", P["gold"]),
            ("Plan_B", "Plan B (3 Kitchens)", P["primary"]),
        ]:
            fig_cmp.add_trace(
                go.Bar(
                    x=m_labels,
                    y=pc_sub[plan_col] / 1e6,
                    name=lbl,
                    marker=dict(color=clr, cornerradius=3),
                    text=[f"{v/1e6:.2f}M" for v in pc_sub[plan_col]],
                    textposition="outside",
                    textfont=dict(size=9.5, color=P["text_muted"]),
                    hovertemplate=f"{lbl}<br>%{{x}}: <b>%{{y:.2f}}M THB</b><extra></extra>",
                )
            )
        fig_cmp.update_layout(barmode="group")
        fig_cmp.update_yaxes(ticksuffix="M", range=[-1.45, 8.3])
        render_chart(
            theme_fig(
                fig_cmp,
                P,
                height=370,
                margin=dict(l=68, r=28, t=54, b=62, pad=4),
            )
        )

    st.markdown("<div style='height:12px'></div>", unsafe_allow_html=True)
    h1, h2 = st.columns(2)
    with h1:
        with st.container(border=True):
            chart_card_header(tr["sb_t"], tr["sb_s"])
            sb = data["sens_planb"]
            sb_cols = list(sb.columns[1:])
            z_sb = sb[sb_cols].values
            txt_sb = [[fmt_k(v) for v in row] for row in z_sb]
            fig_sb = go.Figure(
                go.Heatmap(
                    z=z_sb,
                    x=[f"Ret {float(c)*100:.0f}%" for c in sb_cols],
                    y=[f"Vol {float(v)*100:+.0f}%" for v in sb.iloc[:, 0]],
                    text=txt_sb,
                    texttemplate="%{text}",
                    textfont=dict(size=11),
                    colorscale=diverging_colorscale(P),
                    zmid=0,
                    showscale=False,
                    hovertemplate="%{y}, %{x}<br>Plan B OP: <b>%{z:,.0f} THB</b><extra></extra>",
                )
            )
            render_chart(
                theme_fig(
                    fig_sb,
                    P,
                    height=335,
                    show_legend=False,
                    is_heatmap=True,
                    margin=dict(l=84, r=24, t=26, b=60, pad=6),
                )
            )

    with h2:
        with st.container(border=True):
            chart_card_header(tr["sa_t"], tr["sa_s"])
            sa = data["sens_plana"]
            sa_cols = list(sa.columns[1:])
            z_sa = sa[sa_cols].values
            txt_sa = [[fmt_k(v) for v in row] for row in z_sa]
            fig_sa = go.Figure(
                go.Heatmap(
                    z=z_sa,
                    x=[f"Waste -{float(c)*100:.0f}%" for c in sa_cols],
                    y=[f"Vol {float(v)*100:+.0f}%" for v in sa.iloc[:, 0]],
                    text=txt_sa,
                    texttemplate="%{text}",
                    textfont=dict(size=11),
                    colorscale=diverging_colorscale(P),
                    zmid=0,
                    showscale=False,
                    hovertemplate="%{y}, %{x}<br>Plan A OP: <b>%{z:,.0f} THB</b><extra></extra>",
                )
            )
            render_chart(
                theme_fig(
                    fig_sa,
                    P,
                    height=335,
                    show_legend=False,
                    is_heatmap=True,
                    margin=dict(l=84, r=24, t=26, b=60, pad=6),
                )
            )

    section_label(tr["par_hdr"])
    par = data["par_df"].copy()
    f1, f2, f3 = st.columns([1.2, 1.0, 1.2])
    with f1:
        br_opts = [tr["all_branches"]] + [
            BRANCH_LABELS[k] for k in ["Pattaya_Central", "Pattaya_Beach", "BKK_Sukhumvit", "BKK_Ladprao"]
        ]
        br_pick = st.selectbox(tr["par_branch"], br_opts)
    with f2:
        plan_pick = st.selectbox(tr["par_plan"], ["Plan B (3 Kitchens)", "Baseline (4 Kitchens)"])

    if br_pick != tr["all_branches"]:
        raw_br = [k for k, v in BRANCH_LABELS.items() if v == br_pick][0]
        par = par[par["Kitchen"] == raw_br]

    if plan_pick.startswith("Plan B"):
        par_show = par[
            ["Kitchen", "SKU", "Buffer_Pct", "PlanB_Par_WD", "PlanB_Par_WE", "PlanB_Fcst_3M", "PlanB_Procure_3M"]
        ].copy()
    else:
        par_show = par[
            ["Kitchen", "SKU", "Buffer_Pct", "Base_Par_WD", "Base_Par_WE", "Base_Fcst_3M", "Base_Procure_3M"]
        ].copy()
    par_show.columns = ["Kitchen", "SKU", "Buffer %", "Par WD", "Par WE", "Fcst 3M", "Procure 3M"]

    par_show["Kitchen"] = par_show["Kitchen"].map(BRANCH_LABELS)
    par_show["SKU"] = par_show["SKU"].map(SKU_SHORT)
    par_show["Buffer %"] = par_show["Buffer %"] * 100.0

    with f3:
        st.markdown("<div style='height:26px'></div>", unsafe_allow_html=True)
        st.download_button(
            label=tr["dl_par_btn"],
            data=to_csv_bytes(par_show),
            file_name="FruitBlend24_Par_Levels.csv",
            mime="text/csv",
        )

    render_table(
        par_show,
        col_specs=[
            ("Kitchen", "Kitchen", "text", "left"),
            ("SKU", "SKU", "text", "left"),
            ("Buffer %", "Buffer %", "{:.0f}%", "right"),
            ("Par WD", "Par Weekday", "{:,.0f}", "right"),
            ("Par WE", "Par Weekend", "{:,.0f}", "right"),
            ("Fcst 3M", "Forecast 3M", "{:,.0f}", "right"),
            ("Procure 3M", "Procure 3M", "{:,.0f}", "right"),
        ],
    )


elif nav_idx == 5:
    page_header(tr["p6_eye"], tr["p6_title"], tr["p6_sub"], wb_path.name)

    g_cols = st.columns(4)
    for col, (lbl, val, sub), tone in zip(
        g_cols, [tr["gk1"], tr["gk2"], tr["gk3"], tr["gk4"]], ["pos", "neu", "pos", "gold"]
    ):
        with col:
            kpi_card(lbl, val, sub, tone)

    section_label(tr["assump_hdr"])
    assump_html = "".join(
        f'<div class="finding-row">'
        f'<div class="f-num">0{i+1}</div>'
        f'<div><div class="f-title">{at}</div><div class="f-body">{ab}</div></div>'
        f'</div>'
        for i, (at, ab) in enumerate(tr["assump_items"])
    )
    st.markdown(assump_html, unsafe_allow_html=True)

    section_label(tr["log_hdr"])
    if data["cleaning_log"] is not None:
        st.caption(tr["log_note"])
        render_table(data["cleaning_log"], max_height=500, wrap=True)
    else:
        st.info("Cleaning_Log sheet is not included in the current workbook file.")


else:
    render_slave_chatbot_page(
        data=data,
        wb_path=wb_path,
        P=P,
        is_dark=is_dark,
        lang=lang,
        page_header_fn=page_header,
    )