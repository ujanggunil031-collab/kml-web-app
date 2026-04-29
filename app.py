import streamlit as st

st.write("DEBUG URL:", st.secrets.get("SUPABASE_URL"))

# ================= DEBUG START =================
st.write("🚀 APP STARTED")

import requests
import io
import zipfile
import openpyxl
import re
import datetime
from xml.dom import minidom
from geopy.distance import geodesic
from supabase import create_client, Client

st.set_page_config(page_title="KML Converter", layout="wide")

# ================= SUPABASE =================
try:
    SUPABASE_URL = st.secrets["SUPABASE_URL"]
    SUPABASE_KEY = st.secrets["SUPABASE_KEY"]
    XENDIT_KEY = st.secrets.get("XENDIT_KEY", "")

    # supabase: Client = create_client(SUPABASE_URL, SUPABASE_KEY)

    # 🔥 DEBUG CONNECTION
    st.write("🔗 Testing Supabase connection...")
    test = supabase.table("users").select("*").limit(1).execute()
    st.write("✅ Connection result:", test)

except Exception as e:
    st.error(f"❌ Secrets error: {e}")
    st.stop()

# ================= SESSION =================
if "login" not in st.session_state:
    st.session_state.login = False
    st.session_state.user_data = {}

# ================= LOGIN =================
def login_ui():
    st.title("🔐 Login")

    u = st.text_input("Username")
    p = st.text_input("Password", type="password")

    if st.button("Login"):
        # 🔥 LOGIN SEMENTARA TANPA SUPABASE
        if u == "admin" and p == "admin":
            st.session_state.login = True
            st.session_state.user_data = {"username": "admin"}
            st.success("Login berhasil")
            st.rerun()
        else:
            st.error("Login gagal")

# init session
if "login" not in st.session_state:
    st.session_state.login = False

if not st.session_state.login:
    login_ui()
    st.stop()

# ================= USER =================
user_info = st.session_state.user_data
username = user_info.get("username", "")
quota = user_info.get("quota", 0)

st.sidebar.write(f"User: {username}")
st.sidebar.write(f"Quota: {quota}")

if st.sidebar.button("Logout"):
    st.session_state.login = False
    st.rerun()

# ================= PAYMENT (SAFE) =================
st.sidebar.markdown("---")
st.sidebar.markdown("### 💎 Upgrade Plan")

if not XENDIT_KEY:
    st.sidebar.warning("Payment belum aktif")
else:
    if st.sidebar.button("Upgrade ke PRO"):
        payload = {
            "external_id": f"upgrade_{username}",
            "amount": 50000,
            "description": "Upgrade KML SaaS PRO",
            "payer_email": f"{username}@mail.com"
        }

        try:
            res = requests.post(
                "https://api.xendit.co/v2/invoices",
                auth=(XENDIT_KEY, ""),
                json=payload
            )

            if res.status_code == 200:
                url = res.json().get("invoice_url")
                st.sidebar.success("Invoice dibuat")
                st.sidebar.link_button("💳 Bayar Sekarang", url)
            else:
                st.sidebar.error(res.text)

        except Exception as e:
            st.sidebar.error(f"Error: {e}")

# ================= HELPER =================
def remove_prefixes(xml_text):
    return re.sub(r"<(/?)([\w\-]+):", r"<\1", xml_text)

def get_folder_name(folder):
    names = folder.getElementsByTagName("name")
    return names[0].firstChild.nodeValue.strip() if names and names[0].firstChild else ""

def parse_coords(text):
    coords = []
    for line in text.strip().split():
        parts = [p for p in line.split(",") if p]
        if len(parts) >= 2:
            lon, lat = map(float, parts[:2])
            coords.append((lat, lon))
    return coords

def calculate_length(pm):
    coords_tags = pm.getElementsByTagName("coordinates")
    if coords_tags and coords_tags[0].firstChild:
        coord_list = parse_coords(coords_tags[0].firstChild.nodeValue)
        return sum(
            geodesic(coord_list[i], coord_list[i+1]).meters
            for i in range(len(coord_list)-1)
        )
    return 0

def find_all_folders(node):
    folders = []
    if getattr(node, "tagName", None) == "Folder":
        folders.append(node)
    for child in getattr(node, "childNodes", []):
        if getattr(child, "nodeType", None) == child.ELEMENT_NODE:
            folders.extend(find_all_folders(child))
    return folders

def safe_add(sheet, cell, value):
    sheet[cell] = (sheet[cell].value or 0) + round(value, 2)

def is_true_fat(name):
    up = (name or "").upper()
    return "FAT" in up and "COVER" not in up

def count_fat(line_folder):
    total = 0
    for f in find_all_folders(line_folder):
        if is_true_fat(get_folder_name(f)):
            total += len(f.getElementsByTagName("Placemark"))
    return total

# ================= PROCESS =================
def process_kml(file_bytes, filename):
    try:
        wb = openpyxl.load_workbook("BOQ_Template.xlsx")
        sheet_ae = wb["BoM AE"]
        sheet_bo = wb["BoQ NRO Cluster"]

        # READ FILE
        if filename.lower().endswith(".kmz"):
            with zipfile.ZipFile(io.BytesIO(file_bytes)) as z:
                kml_files = [f for f in z.namelist() if f.endswith(".kml")]
                if not kml_files:
                    raise Exception("KMZ tidak ada KML")
                raw_text = z.read(kml_files[0]).decode("utf-8", errors="ignore")
        else:
            raw_text = file_bytes.decode("utf-8", errors="ignore")

        cleaned = remove_prefixes(raw_text)
        doc = minidom.parseString(cleaned)

        all_folders = find_all_folders(doc.documentElement)

        # ================= FDT =================
        fdt_columns = ["C", "I", "O"]
        fdt_folders = [f for f in all_folders if "FDT" in get_folder_name(f).upper()]

        for idx, fdt_folder in enumerate(fdt_folders[:3]):
            col = fdt_columns[idx]

            # DISTRIBUTION
            for sub in all_folders:
                if "distribution" in get_folder_name(sub).lower():
                    for pm in sub.getElementsByTagName("Placemark"):
                        name_nodes = pm.getElementsByTagName("name")
                        pm_name = (name_nodes[0].firstChild.nodeValue if name_nodes and name_nodes[0].firstChild else "").upper()
                        length = calculate_length(pm)

                        if "LINE A" in pm_name:
                            if "24C" in pm_name: safe_add(sheet_ae, f"{col}2", length)
                            elif "36C" in pm_name: safe_add(sheet_ae, f"{col}6", length)
                            elif "48C" in pm_name: safe_add(sheet_ae, f"{col}10", length)

                        elif "LINE B" in pm_name:
                            if "24C" in pm_name: safe_add(sheet_ae, f"{col}3", length)
                            elif "36C" in pm_name: safe_add(sheet_ae, f"{col}7", length)
                            elif "48C" in pm_name: safe_add(sheet_ae, f"{col}11", length)

                        elif "LINE C" in pm_name:
                            if "24C" in pm_name: safe_add(sheet_ae, f"{col}4", length)
                            elif "36C" in pm_name: safe_add(sheet_ae, f"{col}8", length)
                            elif "48C" in pm_name: safe_add(sheet_ae, f"{col}12", length)

                        elif "LINE D" in pm_name:
                            if "24C" in pm_name: safe_add(sheet_ae, f"{col}5", length)
                            elif "36C" in pm_name: safe_add(sheet_ae, f"{col}9", length)
                            elif "48C" in pm_name: safe_add(sheet_ae, f"{col}13", length)

            # FAT
            for line_folder in fdt_folder.getElementsByTagName("Folder"):
                name = get_folder_name(line_folder).upper()
                total = count_fat(line_folder)

                if name == "LINE A": sheet_ae[f"{col}36"] = total
                elif name == "LINE B": sheet_ae[f"{col}37"] = total
                elif name == "LINE C": sheet_ae[f"{col}38"] = total
                elif name == "LINE D": sheet_ae[f"{col}39"] = total

            # SLING
            total_sling = 0
            for f in all_folders:
                if "sling" in get_folder_name(f).lower():
                    for pm in f.getElementsByTagName("Placemark"):
                        total_sling += calculate_length(pm)

            sheet_ae[f"{col}15"] = round(total_sling, 2)

        # ================= POLE =================
        target_counts = {
            "new pole 7-4": "C54",
            "new pole 7-2.5": "C56",
            "new pole 7-3": "C55",
            "new pole 9-4": "C58",
            "existing pole emr 7-4": "C61",
        }

        totals = {k: 0 for k in target_counts}

        for folder in all_folders:
            name = get_folder_name(folder).lower()
            for key in target_counts:
                if name == key:
                    totals[key] += len(folder.getElementsByTagName("Placemark"))

        for k, v in totals.items():
            sheet_ae[target_counts[k]] = v

        # ================= HP COVER =================
        hp = 0
        for folder in all_folders:
            if "hp cover" in get_folder_name(folder).lower():
                hp += len(folder.getElementsByTagName("Placemark"))

        sheet_bo["O5"] = hp
        sheet_bo["O3"] = filename
        sheet_bo["O4"] = str(datetime.date.today())

        # SAVE
        out = io.BytesIO()
        wb.save(out)
        out.seek(0)

        return out.getvalue(), hp

    except Exception as e:
        return None, str(e)

# ================= UI =================
st.title("🚀 KML to BOQ Converter")

if quota <= 0:
    st.error("Quota habis")
else:
    file = st.file_uploader("Upload KML/KMZ", type=["kml", "kmz"])

    if file and st.button("Proses"):
        with st.spinner("Processing..."):
            result, hp = process_kml(file.getvalue(), file.name)

            if result:
                st.success(f"HP Cover: {hp}")
                st.download_button(
                    "Download Excel",
                    result,
                    file_name=f"hasil_{file.name}.xlsx"
                )
            else:
                st.error(f"Error: {hp}")