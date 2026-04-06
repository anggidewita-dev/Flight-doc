import streamlit as st
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from webdriver_manager.core.os_manager import ChromeType
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from io import BytesIO
from datetime import datetime, timedelta
import time
import requests
import platform
import urllib3
import re
import os

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# --- KONFIGURASI BANDARA ---
ICAO_GROUPS = {
    "S1": ["WADL", "WADD", "WARA", "WADY", "WARR", "WAHS", "WAHQ", "WAHI", "WAHH", "WAOO", "WAGG", "WALS", "WICC", "WIII", "WIHH", "WIPP", "WIMM"],
    "S2": ["WADL", "WADD", "WADS", "WADB", "WATO", "WATU", "WATK", "WATT", "WALL", "WAAA"],
    "S3": ["WADL", "WADS", "WADB", "WADD", "WARA", "WADY", "WARR", "WAHS", "WAHQ", "WAHI", "WAHH", "WAOO", "WAGG", "WALS", "WICC", "WIII", "WIHH", "WIPP", "WIMM", "WATO", "WATU", "WATK", "WATT", "WALL", "WAAA"]
}
ICAO_AW = ["WMKK", "WMKJ", "WSSS", "YPPH"]

WINDTEMP_LEVELS = {"5.000 FT": "850", "10.000 FT": "700", "18.000 FT": "500", "30.000 FT": "300", "34.000 FT": "250", "39.000 FT": "200"}

CHART_MAPPING = {
    "00-03 UTC": {"jam": "06", "offset_hari": 0}, "03-06 UTC": {"jam": "06", "offset_hari": 0},
    "06-09 UTC": {"jam": "12", "offset_hari": 0}, "09-12 UTC": {"jam": "12", "offset_hari": 0},
    "12-15 UTC": {"jam": "18", "offset_hari": 0}, "15-18 UTC": {"jam": "18", "offset_hari": 0},
    "18-21 UTC": {"jam": "00", "offset_hari": 1}, "21-24 UTC": {"jam": "00", "offset_hari": 1}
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
        p_img.paragraph_format.left_indent = Cm(-2.1)
        p_img.paragraph_format.space_before = Pt(0)
        p_img.paragraph_format.space_after = Pt(0)
        r_img = p_img.add_run()
        r_img.add_picture("header.png", width=Cm(20.75), height=Cm(2.35))
    
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(6)
    p_title.paragraph_format.space_after = Pt(12)
    r_title = p_title.add_run(title_text)
    r_title.font.name = 'Cambria'
    r_title.font.size = Pt(12)
    r_title.bold = True

# --- FUNGSI PEMBERSIH & FORMATTER TEKS ---
def clean_weather_text(text, data_type, icao):
    if not text or "Data tidak ditemukan" in text: return text
    text = " ".join(text.split()) # Rapikan spasi

    if data_type == "TAF":
        pattern = r'(TAF\s+(?:AMD\s+|COR\s+)?' + icao + r'\s+\d{6}Z.*)'
        match = re.search(pattern, text, re.IGNORECASE)
        if not match: 
            match = re.search(r'(' + icao + r'\s+\d{6}Z.*)', text, re.IGNORECASE)
            if match: text = "TAF " + match.group(1) 
        else:
            text = match.group(1)

        if text:
            text = text.replace(" PROB", "\nPROB")
            text = text.replace(" TEMPO ", "\nTEMPO ")
            text = text.replace(" BECMG ", "\nBECMG ")
            text = text.replace(" FM", "\nFM")
            text = text.replace(" INTER ", "\nINTER ")
            text = text.replace("\nPROB30\nTEMPO ", "\nPROB30 TEMPO ")
            text = text.replace("\nPROB40\nTEMPO ", "\nPROB40 TEMPO ")

    elif data_type == "METAR":
        pattern = r'((?:METAR|SPECI)\s+(?:COR\s+|AMD\s+)?' + icao + r'\s+\d{6}Z.*)'
        match = re.search(pattern, text, re.IGNORECASE)
        if not match:
            match = re.search(r'(' + icao + r'\s+\d{6}Z.*)', text, re.IGNORECASE)
            if match: text = "METAR " + match.group(1) 
        else:
            text = match.group(1)

    return text.strip()

# --- FUNGSI SCRAPING ---
def get_driver():
    chrome_options = Options()
    chrome_options.add_argument("--headless")
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")
    chrome_options.add_argument("--disable-gpu")
    chrome_options.add_argument("--window-size=1920,1080")
    
    if platform.system() == "Linux":
        service = Service(ChromeDriverManager(chrome_type=ChromeType.CHROMIUM).install())
    else:
        service = Service(ChromeDriverManager().install())
    return webdriver.Chrome(service=service, options=chrome_options)

def scrape_text_bmkg(driver, url, icao_list, data_type):
    results = {icao: "Data tidak ditemukan di server BMKG." for icao in icao_list}
    try:
        driver.get(url)
        wait = WebDriverWait(driver, 15)
        # CHUNK DIKURANGI JADI 2 AGAR BMKG TIDAK NGOS-NGOSAN
        for i in range(0, len(icao_list), 2): 
            chunk = icao_list[i:i + 2]
            input_field = wait.until(EC.presence_of_element_located((By.ID, "stasiun")))
            input_field.clear()
            input_field.send_keys(" ".join(chunk))
            driver.execute_script("arguments[0].click();", driver.find_element(By.XPATH, "//button[@type='submit']"))
            time.sleep(4)
            
            soup = BeautifulSoup(driver.page_source, 'html.parser')
            td_elements = soup.find_all(['td', 'pre'])
            
            for icao in chunk:
                for td in td_elements:
                    raw_content = " ".join(td.get_text(separator=" ").split())
                    # RADAR DIPERKUAT: Cari ICAO + format waktu Zulu (\d{4,6}Z)
                    if icao in raw_content.upper() and re.search(r'\d{4,6}Z', raw_content.upper()) and len(raw_content) > 15:
                        results[icao] = clean_weather_text(raw_content, data_type, icao)
                        break
    except Exception as e:
        pass
    return results

def scrape_all_sigmets(driver):
    try:
        driver.get("https://web-aviation.bmkg.go.id/web/sigmet.php")
        wait = WebDriverWait(driver, 15)
        
        # PENTING: KITA HARUS MENCARI FIR WIIF WAAF DULU AGAR TABEL MUNCUL!
        input_field = wait.until(EC.presence_of_element_located((By.ID, "stasiun")))
        input_field.clear()
        input_field.send_keys("WIIF WAAF")
        driver.execute_script("arguments[0].click();", driver.find_element(By.XPATH, "//button[@type='submit']"))
        time.sleep(5) 
        
        soup = BeautifulSoup(driver.page_source, 'html.parser')
        td_elements = soup.find_all(['td', 'pre'])
        sigmets = []
        
        for td in td_elements:
            text = " ".join(td.get_text(separator=" ").split())
            # Cari pesan yang diawali kode FIR (contoh: WSID21, WVID21) dan ada kata VALID
            if re.match(r'^W[SVA-Z]{1}[A-Z]{2}\d{2}\s+', text.upper()) or "SIGMET" in text.upper():
                if "VALID" in text.upper() and text not in sigmets:
                    sigmets.append(text)
                    
        if sigmets:
            return sigmets
        else:
            return ["Tidak ada data SIGMET yang aktif di server BMKG saat ini."]
    except Exception as e:
        return [f"Gagal mengambil SIGMET: {e}"]

def fetch_awc_data_api(icao_list, data_type):
    results = {icao: "Data tidak ditemukan di server AWC." for icao in icao_list}
    try:
        dt = "metar" if data_type == "METAR" else "taf"
        url = f"https://aviationweather.gov/api/data/{dt}?ids={','.join(icao_list)}&format=raw"
        resp = requests.get(url, headers={"User-Agent": "Mozilla/5.0"}, timeout=15)
        
        if resp.status_code == 200:
            lines = resp.text.split('\n')
            for icao in icao_list:
                for line in lines:
                    if icao in line.upper() and len(line) > 15:
                        clean_line = " ".join(line.split())
                        if not clean_line.endswith('='): clean_line += "="
                        results[icao] = clean_weather_text(clean_line, data_type, icao)
                        break
    except:
        pass
    return results

# --- FUNGSI GAMBAR ABSOLUTE ---
def fetch_image_via_selenium(driver, doc, url, label_text, img_width, img_height):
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
        p_img.add_run().add_picture(BytesIO(img_bytes), width=img_width, height=img_height)
    except:
        doc.add_paragraph(f"{label_text} [Gambar belum rilis]")

def fetch_high_sigwx_smart(driver, doc, target_jam, label_text, img_width, img_height):
    try:
        driver.get("https://web-aviation.bmkg.go.id/web/sigwx_high_level.php")
        options = WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.ID, "type"))).find_elements(By.TAG_NAME, "option")
        filename = None
        for opt in options:
            if f"_{target_jam}00_" in opt.get_attribute("value"):
                filename = opt.get_attribute("value")
                break
        if filename:
            fetch_image_via_selenium(driver, doc, f"https://web-aviation.bmkg.go.id/model/highsigwx/{filename}", label_text, img_width, img_height)
        else:
            doc.add_paragraph(f"{label_text} [File jam {target_jam} UTC tidak ditemukan]")
    except:
        doc.add_paragraph(f"{label_text} [Gagal memuat High SIGWX]")

# --- UI STREAMLIT ---
st.set_page_config(page_title="Flight Doc Pro", layout="wide")
st.title("👨‍✈️ Flight Document Generator (V23 Redemption)")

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
    
    # FORMAT DEFAULT DOKUMEN (CALIBRI 11)
    style = doc.styles['Normal']
    font = style.font
    font.name = 'Calibri'
    font.size = Pt(11)

    # FOOTER DOKUMEN (CALIBRI 11)
    footer = doc.sections[0].footer
    p_foot = footer.paragraphs[0]
    p_foot.text = f"Flight Date: {flight_date.strftime('%d %B %Y')} | Validity: {validity}\nGenerated: {datetime.now().strftime('%Y-%m-%d %H:%M')} UTC"
    p_foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for run in p_foot.runs:
        run.font.name = 'Calibri'
        run.font.size = Pt(11)

    status = st.empty()
    driver = get_driver()
    
    try:
        if s1:
            status.text("Memproses TAFOR Domestic...")
            all_taf_s1 = scrape_text_bmkg(driver, "https://web-aviation.bmkg.go.id/web/taf.php", ICAO_GROUPS["S1"], "TAF")
            add_section_header(doc, "Domestic TAFS by Route Corridor: Indonesia")
            for icao in ICAO_GROUPS["S1"]: doc.add_paragraph(all_taf_s1.get(icao, "Not Found"))
        
        if s2:
            status.text("Memproses TAFOR International...")
            all_taf_s2 = scrape_text_bmkg(driver, "https://web-aviation.bmkg.go.id/web/taf.php", ICAO_GROUPS["S2"], "TAF")
            all_taf_aw = fetch_awc_data_api(ICAO_AW, "TAF")
            
            if s1: doc.add_page_break()
            add_section_header(doc, "International TAFS by Route Corridor: Indonesia")
            for icao in ICAO_GROUPS["S2"]: doc.add_paragraph(all_taf_s2.get(icao, "Not Found"))
            for icao in ICAO_AW: doc.add_paragraph(all_taf_aw.get(icao, "Not Found"))

        if s3:
            status.text("Memproses METAR...")
            data_metar = scrape_text_bmkg(driver, "https://web-aviation.bmkg.go.id/web/metar_speci.php", ICAO_GROUPS["S3"], "METAR")
            data_metar_aw = fetch_awc_data_api(ICAO_AW, "METAR")
            
            if s1 or s2: doc.add_page_break()
            add_section_header(doc, "METAR")
            for icao in ICAO_GROUPS["S3"]: doc.add_paragraph(data_metar.get(icao, "Not Found"))
            for icao in ICAO_AW: doc.add_paragraph(data_metar_aw.get(icao, "Not Found"))

        if s4:
            status.text("Menyapu Bersih Data SIGMET...")
            all_sigmets = scrape_all_sigmets(driver)
            
            if s1 or s2 or s3: doc.add_page_break()
            add_section_header(doc, "SIGMET")
            for sigmet_text in all_sigmets: 
                doc.add_paragraph(sigmet_text)

        if s5 or s7:
            rules = CHART_MAPPING[validity]
            t_jam = rules["jam"]
            t_date = flight_date + timedelta(days=rules["offset_hari"])
            Y, M, D = t_date.strftime("%Y"), t_date.strftime("%m"), t_date.strftime("%d")
            
            if s5:
                status.text("Memproses Citra Satelit & SIGWX...")
                if s1 or s2 or s3 or s4: doc.add_page_break()
                add_section_header(doc, "SATELLITE IMAGE and SIGNIFICANT WEATHER")
                
                fetch_image_via_selenium(driver, doc, "https://inderaja.bmkg.go.id/IMAGE/HIMA/H08_EH_Indonesia.png", "Satelit Himawari-9", img_width=Cm(15.24), img_height=Cm(10.18))
                med_url = f"https://web-aviation.bmkg.go.id/model/mediumsigwx/{Y}/{M}/sigwx_{Y}{M}{D}{t_jam}00.jpeg"
                fetch_image_via_selenium(driver, doc, med_url, f"Medium Level SIGWX ({t_jam} UTC)", img_width=Cm(15.24), img_height=Cm(8.57))
                fetch_high_sigwx_smart(driver, doc, t_jam, f"High Level SIGWX ({t_jam} UTC)", img_width=Cm(15.24), img_height=Cm(12.63))
            
            if s7:
                status.text("Memproses Peta Windtemp...")
                if s1 or s2 or s3 or s4 or s5: doc.add_page_break()
                
                for fl_text, code in WINDTEMP_LEVELS.items():
                    wt_url = f"https://web-aviation.bmkg.go.id/model/windtemp/{code}_{t_jam}.png"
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
    st.download_button("📥 Download Final Document", buf, f"Flight_Doc_{validity}.docx")
