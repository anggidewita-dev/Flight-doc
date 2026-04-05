import streamlit as st
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches, Pt, Cm  # Tambahan unit Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from io import BytesIO
from datetime import datetime, timedelta
import time
import requests
import urllib3
import re
import os

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# --- KONFIGURASI BANDARA ---
ICAO_GROUPS = {
    "S1": ["WADL", "WADD", "WARA", "WADY", "WARR", "WAHS", "WAHQ", "WAHI", "WAHH", "WAOO", "WAGG", "WALS", "WICC", "WIII", "WIHH", "WIPP", "WIMM"],
    "S2": ["WADL", "WADD", "WADS", "WADB", "WATO", "WATU", "WATK", "WATT", "WALL", "WAAA"],
    "S3": ["WADL", "WADS", "WADB", "WADD", "WARA", "WADY", "WARR", "WAHS", "WAHQ", "WAHI", "WAHH", "WAOO", "WAGG", "WALS", "WICC", "WIII", "WIHH", "WIPP", "WIMM", "WATO", "WATU", "WATK", "WATT", "WALL", "WAAA"],
    "S4": ["WAAF", "WIIF"]
}
ICAO_AW = ["WMKK", "WMKJ", "WSSS", "YPPH"]

WINDTEMP_LEVELS = {
    "5.000 FT": "850", 
    "10.000 FT": "700", 
    "18.000 FT": "500", 
    "30.000 FT": "300", 
    "34.000 FT": "250", 
    "39.000 FT": "200"
}

CHART_MAPPING = {
    "00-03 UTC": {"jam": "06", "offset_hari": 0},
    "03-06 UTC": {"jam": "06", "offset_hari": 0},
    "06-09 UTC": {"jam": "12", "offset_hari": 0},
    "09-12 UTC": {"jam": "12", "offset_hari": 0},
    "12-15 UTC": {"jam": "18", "offset_hari": 0},
    "15-18 UTC": {"jam": "18", "offset_hari": 0},
    "18-21 UTC": {"jam": "00", "offset_hari": 1},
    "21-24 UTC": {"jam": "00", "offset_hari": 1}
}

# --- FUNGSI LAYOUT DOKUMEN ---
def setup_document_margins(doc):
    for section in doc.sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

def add_section_header(doc, title_text, include_image=True):
    if include_image and os.path.exists("header.png"):
        p_img = doc.add_paragraph()
        # Hack untuk simulasi "Absolute Position -2.1 cm"
        p_img.paragraph_format.left_indent = Cm(-2.1)
        p_img.paragraph_format.space_before = Pt(0)
        p_img.paragraph_format.space_after = Pt(0)
        r_img = p_img.add_run()
        # Ukuran presisi Header sesuai request
        r_img.add_picture("header.png", width=Cm(20.75), height=Cm(2.35))
    
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(6)
    p_title.paragraph_format.space_after = Pt(12)
    r_title = p_title.add_run(title_text)
    r_title.font.name = 'Cambria'
    r_title.font.size = Pt(12)
    r_title.bold = True

# --- FUNGSI PEMBERSIH TEKS ---
def clean_weather_text(text, data_type, icao):
    if "Data tidak ditemukan" in text:
        return text
    text = " ".join(text.split())
    if data_type == "TAF":
        pattern = r'(TAF\s+(?:AMD\s+|COR\s+)?' + icao + r'\s+\d{6}Z.*)'
        match = re.search(pattern, text, re.IGNORECASE)
        if not match: 
            match = re.search(r'(' + icao + r'\s+\d{6}Z.*)', text, re.IGNORECASE)
        if match:
            text = match.group(1)
            text = text.replace(" TEMPO ", "\nTEMPO ")
            text = text.replace(" BECMG ", "\nBECMG ")
            text = text.replace(" FM", "\nFM")
            text = text.replace(" PROB", "\nPROB")
            text = text.replace(" INTER ", "\nINTER ")
    elif data_type == "METAR":
        pattern = r'((?:METAR|SPECI)\s+(?:COR\s+|AMD\s+)?' + icao + r'\s+\d{6}Z.*)'
        match = re.search(pattern, text, re.IGNORECASE)
        if not match: 
            match = re.search(r'(' + icao + r'\s+\d{6}Z.*)', text, re.IGNORECASE)
        if match:
            text = match.group(1)
    return text

# --- FUNGSI SCRAPING ---
def get_driver():
    chrome_options = Options()
    chrome_options.add_argument("--headless")
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")
    chrome_options.add_argument("--disable-gpu")
    chrome_options.add_argument("--window-size=1920,1080")
    
    # Konfigurasi khusus untuk Streamlit Cloud Linux
    from webdriver_manager.chrome import ChromeDriverManager
    from webdriver_manager.core.os_manager import ChromeType
    
    service = Service(ChromeDriverManager(chrome_type=ChromeType.CHROMIUM).install())
    return webdriver.Chrome(service=service, options=chrome_options)

def scrape_text_ironclad(driver, url, icao_list, data_type):
    results = {icao: "Data tidak ditemukan di server BMKG." for icao in icao_list}
    try:
        driver.get(url)
        wait = WebDriverWait(driver, 15)
        chunk_size = 3
        for i in range(0, len(icao_list), chunk_size):
            chunk = icao_list[i:i + chunk_size]
            input_field = wait.until(EC.presence_of_element_located((By.ID, "stasiun")))
            input_field.clear()
            input_field.send_keys(" ".join(chunk))
            search_button = driver.find_element(By.XPATH, "//button[@type='submit']")
            driver.execute_script("arguments[0].click();", search_button)
            time.sleep(4)
            soup = BeautifulSoup(driver.page_source, 'html.parser')
            td_elements = soup.find_all(['td', 'pre'])
            for icao in chunk:
                for td in td_elements:
                    raw_content = " ".join(td.get_text(separator=" ").split())
                    if icao in raw_content.upper() and (len(raw_content) > 20):
                        results[icao] = clean_weather_text(raw_content, data_type, icao)
                        break
    except:
        pass
    return results

def scrape_awc(driver, icao_list, data_type):
    results = {icao: f"Data tidak ditemukan di server AWC." for icao in icao_list}
    try:
        driver.get("https://aviationweather.gov/data/metar/")
        wait = WebDriverWait(driver, 15)
        input_field = wait.until(EC.presence_of_element_located((By.ID, "id")))
        input_field.clear()
        input_field.send_keys(",".join(icao_list))
        metar_cb = driver.find_element(By.ID, "metar")
        taf_cb = driver.find_element(By.ID, "taf")
        
        if data_type == "METAR":
            if not metar_cb.is_selected(): driver.execute_script("arguments[0].click();", metar_cb)
            if taf_cb.is_selected(): driver.execute_script("arguments[0].click();", taf_cb)
        elif data_type == "TAF":
            if metar_cb.is_selected(): driver.execute_script("arguments[0].click();", metar_cb)
            if not taf_cb.is_selected(): driver.execute_script("arguments[0].click();", taf_cb)
            
        btn = driver.find_element(By.ID, "go_btn")
        driver.execute_script("arguments[0].click();", btn)
        time.sleep(4)
        soup = BeautifulSoup(driver.page_source, 'html.parser')
        code_blocks = soup.find_all('code')
        for icao in icao_list:
            for block in code_blocks:
                raw_text = " ".join(block.get_text(separator=" ").split())
                if icao in raw_text.upper() and len(raw_text) > 15:
                    results[icao] = clean_weather_text(raw_text, data_type, icao)
                    break
    except:
        pass
    return results

# --- FUNGSI GAMBAR DENGAN UKURAN ABSOLUT (Cm) ---
def fetch_image_via_selenium(driver, doc, url, label_text, img_width=None, img_height=None):
    try:
        driver.get(url)
        time.sleep(2)
        img_element = WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.TAG_NAME, "img")))
        img_bytes = img_element.screenshot_as_png
        
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        p.add_run(label_text).bold = True
        
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_after = Pt(10)
        
        r_img = p_img.add_run()
        # Masukkan ukuran spesifik jika diberikan
        if img_width and img_height:
            r_img.add_picture(BytesIO(img_bytes), width=img_width, height=img_height)
        elif img_width:
            r_img.add_picture(BytesIO(img_bytes), width=img_width)
        else:
            r_img.add_picture(BytesIO(img_bytes))
    except:
        doc.add_paragraph(f"{label_text} [Gambar belum rilis]")

def fetch_high_sigwx_smart(driver, doc, target_jam, label_text, img_width=None, img_height=None):
    try:
        driver.get("https://web-aviation.bmkg.go.id/web/sigwx_high_level.php")
        select_box = WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.ID, "type")))
        options = select_box.find_elements(By.TAG_NAME, "option")
        filename = None
        target_str = f"_{target_jam}00_"
        for opt in options:
            val = opt.get_attribute("value")
            if target_str in val:
                filename = val
                break
        if filename:
            fetch_image_via_selenium(driver, doc, f"https://web-aviation.bmkg.go.id/model/highsigwx/{filename}", label_text, img_width, img_height)
        else:
            doc.add_paragraph(f"{label_text} [File jam {target_jam} UTC tidak ditemukan]")
    except:
        doc.add_paragraph(f"{label_text} [Gagal memuat High SIGWX]")

# --- UI STREAMLIT ---
st.set_page_config(page_title="Flight Doc Pro", layout="wide")
st.title("👨‍✈️ Flight Document Generator (Pixel Perfect)")

with st.sidebar:
    st.header("⚙️ Setting")
    flight_date = st.date_input("Tanggal Flight:", datetime.utcnow().date())
    validity = st.selectbox("Validity Period:", list(CHART_MAPPING.keys()))
    st.divider()
    s1 = st.checkbox("Section 1 (TAF Domestic)", True)
    s2 = st.checkbox("Section 2 (TAF International)", True)
    s3 = st.checkbox("Section 3 (METAR)", True)
    s4 = st.checkbox("Section 4 (SIGMET)", True)
    s5 = st.checkbox("Section 5 & 6 (Sat & SIGWX)", True)
    s7 = st.checkbox("Section 7 (Windtemp)", True)

if st.button("🚀 MULAI GENERATE", type="primary"):
    doc = Document()
    setup_document_margins(doc) 
    
    # FORMAT DEFAULT DOKUMEN (ARIAL 11)
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Arial'
    font.size = Pt(11)

    # FOOTER DOKUMEN
    footer = doc.sections[0].footer
    p_foot = footer.paragraphs[0]
    p_foot.text = f"Flight Date: {flight_date.strftime('%d %B %Y')} | Validity: {validity}\nGenerated: {datetime.now().strftime('%Y-%m-%d %H:%M')} UTC"
    p_foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in p_foot.runs:
        run.font.name = 'Arial'
        run.font.size = Pt(11)

    status = st.empty()
    driver = get_driver()
    
    try:
        if s1:
            status.text("Memproses TAFOR Domestic...")
            all_taf_s1 = scrape_text_ironclad(driver, "https://web-aviation.bmkg.go.id/web/taf.php", ICAO_GROUPS["S1"], "TAF")
            add_section_header(doc, "Domestic TAFS by Route Corridor: Indonesia")
            for icao in ICAO_GROUPS["S1"]: 
                doc.add_paragraph(all_taf_s1.get(icao, "Not Found"))
        
        if s2:
            status.text("Memproses TAFOR International...")
            all_taf_s2 = scrape_text_ironclad(driver, "https://web-aviation.bmkg.go.id/web/taf.php", ICAO_GROUPS["S2"], "TAF")
            all_taf_aw = scrape_awc(driver, ICAO_AW, "TAF")
            if s1: doc.add_page_break()
            add_section_header(doc, "International TAFS by Route Corridor: Indonesia")
            for icao in ICAO_GROUPS["S2"]: doc.add_paragraph(all_taf_s2.get(icao, "Not Found"))
            for icao in ICAO_AW: doc.add_paragraph(all_taf_aw.get(icao, "Not Found"))

        if s3:
            status.text("Memproses METAR...")
            data_metar = scrape_text_ironclad(driver, "https://web-aviation.bmkg.go.id/web/metar_speci.php", ICAO_GROUPS["S3"], "METAR")
            data_metar_aw = scrape_awc(driver, ICAO_AW, "METAR")
            if s1 or s2: doc.add_page_break()
            add_section_header(doc, "METAR")
            for icao in ICAO_GROUPS["S3"]: doc.add_paragraph(data_metar.get(icao, "Not Found"))
            for icao in ICAO_AW: doc.add_paragraph(data_metar_aw.get(icao, "Not Found"))

        if s4:
            status.text("Memproses SIGMET...")
            data_sigmet = scrape_text_ironclad(driver, "https://web-aviation.bmkg.go.id/web/sigmet.php", ICAO_GROUPS["S4"], "SIGMET")
            if s1 or s2 or s3: doc.add_page_break()
            add_section_header(doc, "SIGMET")
            for icao in ICAO_GROUPS["S4"]: doc.add_paragraph(data_sigmet.get(icao, "Not Found"))

        if s5 or s7:
            rules = CHART_MAPPING[validity]
            t_jam = rules["jam"]
            t_date = flight_date + timedelta(days=rules["offset_hari"])
            Y, M, D = t_date.strftime("%Y"), t_date.strftime("%m"), t_date.strftime("%d")
            
            if s5:
                status.text("Memproses Citra Satelit & SIGWX...")
                if s1 or s2 or s3 or s4: doc.add_page_break()
                add_section_header(doc, "SATELLITE IMAGE and SIGNIFICANT WEATHER")
                
                # UKURAN PRESISI SESUAI REQUEST USER (Dalam cm)
                fetch_image_via_selenium(driver, doc, "https://inderaja.bmkg.go.id/IMAGE/HIMA/H08_EH_Indonesia.png", "Satelit Himawari-9", img_width=Cm(15.24), img_height=Cm(10.18))
                
                med_url = f"https://web-aviation.bmkg.go.id/model/mediumsigwx/{Y}/{M}/sigwx_{Y}{M}{D}{t_jam}00.jpeg"
                fetch_image_via_selenium(driver, doc, med_url, f"Medium Level SIGWX ({t_jam} UTC)", img_width=Cm(15.24), img_height=Cm(8.57))
                
                fetch_high_sigwx_smart(driver, doc, t_jam, f"High Level SIGWX ({t_jam} UTC)", img_width=Cm(15.24), img_height=Cm(12.63))
            
            if s7:
                status.text("Memproses Peta Windtemp...")
                if s1 or s2 or s3 or s4 or s5: doc.add_page_break()
                
                for fl_text, code in WINDTEMP_LEVELS.items():
                    wt_url = f"https://web-aviation.bmkg.go.id/model/windtemp/{code}_{t_jam}.png"
                    # Windtemp diset ke ukuran fix (16.23 cm x 11.2 cm)
                    fetch_image_via_selenium(driver, doc, wt_url, f"WIND TEMP {fl_text}", img_width=Cm(16.23), img_height=Cm(11.2))

    except Exception as e:
        st.error(f"Terjadi kesalahan: {e}")
        
    finally:
        driver.quit()

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    status.text("✅ DOKUMEN SIAP CETAK!")
    st.balloons()
    st.download_button("📥 Download Flight Document (Rapi)", buf, f"Flight_Doc_{validity}.docx")