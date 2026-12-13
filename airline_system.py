"""
✈️ Comprehensive Airline & Fleet Management System (Enterprise Edition)
GUI Framework: Python Tkinter + Integrated SQLite Core Database Layer
Automated Modules: 1-Year Dataset Core, ReportLab PDF Receipts, Matplotlib Analytics Charts
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3
import hashlib
import os
import random
import string
import re
import qrcode
import io
import json
import threading
import webbrowser
import requests
from http.server import HTTPServer, BaseHTTPRequestHandler
from datetime import datetime, timedelta

# Conditional dependencies for advanced features
try:
    import openpyxl
    from openpyxl import Workbook
except ImportError:
    Workbook = None

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image
    from reportlab.lib.enums import TA_CENTER
    from reportlab.lib.units import cm
except ImportError:
    SimpleDocTemplate = None

try:
    import matplotlib
    matplotlib.use("TkAgg")
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
except ImportError:
    plt = None

# ─────────────────────────────────────────────────────────────────────────────
# THEME / COLOURS — ORIGINAL SKYLINE (Deep Navy)
# ─────────────────────────────────────────────────────────────────────────────
BG         = "#0A0E27"        # deep navy
CARD       = "#141830"        # card background
ACCENT     = "#2563EB"        # electric blue
ACCENT2    = "#7C3AED"        # purple
SUCCESS    = "#10B981"        # emerald
DANGER     = "#EF4444"        # red
WARNING    = "#F59E0B"        # amber
TEXT       = "#F1F5F9"        # near-white
TEXT_DIM   = "#94A3B8"        # muted slate
BORDER     = "#1E2A4A"        # subtle border
HOVER      = "#1E3A8A"        # blue hover

# Light Mode override for specific sections
L_BG      = "#F1F5F9"
L_CARD    = "#FFFFFF"
L_TEXT    = "#0F172A"
L_BORDER  = "#CBD5E1"

# Global State Validation Bounds
LIGHT_BLUE = "#93C5FD"
DARK_BLUE  = "#1D4ED8"
LIGHT_GRN  = "#A7F3D0"
DARK_GRN   = "#047857"

FONT_TITLE  = ("Segoe UI", 24, "bold")
FONT_H1     = ("Segoe UI", 18, "bold")
FONT_H2     = ("Segoe UI", 14, "bold")
FONT_BODY   = ("Segoe UI", 11)
FONT_SMALL  = ("Segoe UI", 9)
FONT_MONO   = ("Courier New", 10)

DB_PATH = os.path.join(os.path.dirname(__file__), "airline.db")
EXCEL_PATH = os.path.join(os.path.dirname(__file__), "flights_1year.xlsx")

def get_conn():
    return sqlite3.connect(DB_PATH)

def hash_pw(pw: str) -> str:
    return hashlib.sha256(pw.encode()).hexdigest()

# ─────────────────────────────────────────────────────────────────────────────
# CORE GLOBAL VALIDATION HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def check_zero_pattern(val: str) -> bool:
    """Blocks inputs containing exclusively zeroes of any width length."""
    if not val:
        return False
    return bool(re.match(r"^0+$", val.strip()))

def validate_full_name(name: str) -> bool:
    """
    Validates profile names under the following rules:
    - Contains only alphabetic letters (A-Z, a-z) and single spaces.
    - Length must be between 3 and 30 characters (inclusive).
    - User must enter at least one word.
    - Each word must contain at least 2 letters.
    - No numbers or special characters are allowed.
    - No leading, trailing, or multiple consecutive spaces.
    - Reject common invalid inputs such as 'asdf', 'qwerty', 'test', 'zxcv' (case-insensitive substrings).
    - Reject consecutive repeated characters (3 or more, e.g., 'Aaaaaaa' or 'aaa', case-insensitive).
    - Reject gibberish / keyboard mash (e.g. 5+ consecutive consonants/vowels, unless containing typical blends like 'str'/'sch').
    """
    if not name:
        return False
    
    # 1. Name length check: between 3 and 30 characters
    if not (3 <= len(name) <= 30):
        return False

    # 2. Structural pattern: only letters separated by single space
    # enforce each word containing at least 2 letters
    # starts and ends with a word (no leading/trailing whitespace), single spaces only
    if not re.match(r"^[a-zA-Z]{2,}(?: [a-zA-Z]{2,})*$", name):
        return False

    # 3. Reject common invalid inputs: 'asdf', 'qwerty', 'test', 'zxcv' (case-insensitive substrings)
    invalid_substrings = {"asdf", "qwerty", "test", "zxcv"}
    name_lower = name.lower()
    if any(sub in name_lower for sub in invalid_substrings):
        return False

    # 4. Reject repeated character patterns of 3 or more (e.g. 'Aaaaaaa', 'aaa', case-insensitive)
    if re.search(r"(?i)([a-z])\1\1", name):
        return False

    # 5. Reject gibberish consonant and vowel mash patterns in any word
    words = name_lower.split()
    for w in words:
        # Reject 5 or more consecutive vowels (e.g. 'aeiouy' blends like 'aeiou')
        if re.search(r"[aeiouy]{5,}", w):
            return False
            
        # Find 5 or more consecutive consonants
        consonants_seqs = re.findall(r"[b-df-hj-np-tv-z]{5,}", w)
        for seq in consonants_seqs:
            # Allow common multi-consonant blends in names (e.g., 'str' in Armstrong, 'sch' in Schmidt)
            if not ("str" in seq or "sch" in seq):
                return False

    return True

def validate_email_logic(email: str) -> bool:
    """Standard Validation: Cannot start with number, numbers only after 4 letters, max 30 chars."""
    if len(email) > 30 or not email: return False
    if not re.match(r"^[a-zA-Z]{4}", email): return False
    return bool(re.match(r"^[a-zA-Z]{4}[a-zA-Z0-9.\-_]*@[\w\-]+\.(com|in|ac)$", email))

def validate_phone_logic(phone: str) -> bool:
    """Exactly 10 digits, no letters."""
    return bool(re.match(r"^\d{10}$", phone))

def validate_password_strength(password: str) -> tuple[bool, str, str]:
    """8-12 characters, combo of letters, numbers, special characters."""
    if len(password) < 8 or len(password) > 12:
        return False, "❌ Passwords must be 8-12 characters.", DANGER
    
    has_letter = bool(re.search(r"[a-zA-Z]", password))
    has_num = bool(re.search(r"\d", password))
    has_special = bool(re.search(r"[@$!%*?&#]", password))
    
    if not (has_letter and has_num and has_special):
        return False, "❌ Use combination of Letters, Numbers, and Special characters.", DANGER
    
    return True, "✨ Strong cryptographic pass sequence identified.", SUCCESS

def validate_pnr_logic(pnr: str) -> bool:
    """9 characters, alphanumeric, no all-zeros."""
    if len(pnr) != 9: return False
    if pnr == "000000000": return False
    return bool(re.match(r"^[a-zA-Z0-9]{9}$", pnr))

OFFICIAL_AIRPORT_DATASET = [
        {"state": "Bihar", "airport": "Jaiprakash Narayan International Airport", "city": "Patna"},
        {"state": "Andaman and Nicobar Islands", "airport": "Veer Savarkar International Airport", "city": "Port Blair"},
        {"state": "Andhra Pradesh", "airport": "Rajiv Gandhi International Airport", "city": "Hyderabad"},
        {"state": "Assam", "airport": "Lokpriya Gopinath Bordoloi International Airport", "city": "Guwahati"},
        {"state": "Delhi", "airport": "Indira Gandhi International Airport", "city": "New Delhi"},
        {"state": "Goa", "airport": "Dabolim Airport", "city": "Whole state"},
        {"state": "Gujarat", "airport": "Sardar Vallabhbhai Patel International Airport", "city": "Ahmedabad"},
        {"state": "Karnataka", "airport": "Bengaluru International Airport", "city": "Bengaluru"},
        {"state": "Karnataka", "airport": "Mangalore Airport", "city": "Mangalore"},
        {"state": "Kerala", "airport": "Cochin International Airport", "city": "Cochin"},
        {"state": "Kerala", "airport": "Trivandrum International Airport", "city": "Trivandrum"},
        {"state": "Kerala", "airport": "Calicut International Airport", "city": "Calicut"},
        {"state": "Madhya Pradesh", "airport": "Raja Bhoj Airport", "city": "Bhopal"},
        {"state": "Madhya Pradesh", "airport": "Devi Ahilyabai Holkar Airport", "city": "Indore"},
        {"state": "Maharashtra", "airport": "Chhatrapati Shivaji International Airport", "city": "Mumbai"},
        {"state": "Maharashtra", "airport": "Dr. Babasaheb Ambedkar International Airport", "city": "Nagpur"},
        {"state": "Maharashtra", "airport": "Pune Airport", "city": "Pune"},
        {"state": "Rajasthan", "airport": "Jaiprakash Narayan International Airport", "city": "Jaipur"},
        {"state": "Rajasthan", "airport": "Jaipur International Airport", "city": "Jaipur"},
        {"state": "Tamil Nadu", "airport": "Chennai International Airport", "city": "Chennai"},
        {"state": "Tamil Nadu", "airport": "Tiruchirapalli International Airport", "city": "Tiruchirapalli"},
        {"state": "Uttar Pradesh", "airport": "Taj International Airport", "city": "Greater Noida"},
        {"state": "Uttar Pradesh", "airport": "Amausi Airport", "city": "Lucknow"},
        {"state": "Uttar Pradesh", "airport": "Varanasi Airport", "city": "Varanasi"},
        {"state": "West Bengal", "airport": "Netaji Subhash Chandra Bose International", "city": "Kolkata"}
    ]

def validate_airport_name_and_city(name: str, city: str) -> tuple[bool, dict | None]:
    """
    Validates that the airport name exists in the official dataset, and its associated
    city matches the official record. Returns (is_valid, matched_entry_dict).
    Matches are case-insensitive.
    """
    name_clean = name.strip().lower()
    city_clean = city.strip().lower()
    for entry in OFFICIAL_AIRPORT_DATASET:
        entry_ap = entry["airport"].lower()
        alt_entry_ap = entry_ap[:-8] if entry_ap.endswith(" airport") else entry_ap
        alt_name = name_clean[:-8] if name_clean.endswith(" airport") else name_clean
        if name_clean == entry_ap or alt_name == entry_ap or name_clean == alt_entry_ap:
            if entry["city"].lower() == city_clean:
                return True, entry
            else:
                return False, entry
    return False, None

def validate_airport_id(aid: str, state: str) -> bool:
    """
    Validates that the airport ID starts with the first 3 characters of the state in uppercase,
    followed by exactly 3 numbers (except '000').
    """
    aid_clean = aid.strip().upper()
    if len(aid_clean) != 6: return False
    state_prefix = state[:3].upper()
    if not aid_clean.startswith(state_prefix): return False
    num_part = aid_clean[3:]
    if not num_part.isdigit() or num_part == "000": return False
    return True

def validate_city_for_dispatch(city_name: str) -> bool:
    """
    Validates case-insensitively that city_name is a valid operational city,
    by querying the database's `airports` table and checking the official hub dataset.
    """
    if not city_name:
        return False
    city_clean = city_name.strip().lower()
    
    # 1. Fetch cities dynamically from database airports
    db_cities = set()
    try:
        conn = sqlite3.connect(DB_PATH)
        c = conn.cursor()
        c.execute("SELECT DISTINCT city FROM airports")
        for row in c.fetchall():
            if row[0]:
                db_cities.add(row[0].strip().lower())
        conn.close()
    except Exception:
        pass
        
    # 2. Extract cities from official airport dataset
    official_cities = {entry["city"].strip().lower() for entry in OFFICIAL_AIRPORT_DATASET if entry.get("city")}
    
    # 3. Fallback / Excel-bootstrapped cities
    fallback_cities = {
        "patna", "port blair", "hyderabad", "guwahati", "ahmedabad", "bengaluru", 
        "mangalore", "cochin", "trivandrum", "calicut", "bhopal", "indore", 
        "mumbai", "nagpur", "pune", "jaipur", "chennai", "tiruchirapalli", 
        "greater noida", "lucknow", "varanasi", "kolkata", "surat", "chandigarh", 
        "mysore", "bhubaneswar", "amritsar", "coimbatore", "goa", "delhi"
    }

    # Normalize Goa/Whole state
    if "goa" in db_cities or "goa" in fallback_cities:
        official_cities.add("goa")
        official_cities.add("whole state")

    return (city_clean in db_cities or 
            city_clean in official_cities or 
            city_clean in fallback_cities)


def get_tier_info(points: int) -> tuple[str, str]:
    """Returns (Tier Name, Color Hex) based on loyalty points."""
    if points >= 5000:
        return "Platinum", "#E5E4E2"
    elif points >= 2000:
        return "Gold", "#FFD700"
    return "Silver", "#94A3B8"

def get_dist(la1, lo1, la2, lo2):
    """Native Python Haversine formula implementation for high-precision distance calculation."""
    import math
    phi1, phi2 = math.radians(la1), math.radians(la2)
    dphi, dlam = math.radians(la2-la1), math.radians(lo2-lo1)
    a = math.sin(dphi/2)**2 + math.cos(phi1)*math.cos(phi2)*math.sin(dlam/2)**2
    return 6371 * 2 * math.atan2(math.sqrt(a), math.sqrt(1-a))

def gen_qr_code(data: str) -> io.BytesIO:
    """Generates a QR code image as a BytesIO stream."""
    qr = qrcode.QRCode(version=1, box_size=4, border=2)
    qr.add_data(data)
    qr.make(fit=True)
    img = qr.make_image(fill_color="#2563EB", back_color="white")
    img_io = io.BytesIO()
    img.save(img_io)
    img_io.seek(0)
    return img_io

# ─────────────────────────────────────────────────────────────────────────────
# DATABASE SYSTEM ARCHITECTURE & 1-YEAR DATASET BOOTSTRAPPER
# ─────────────────────────────────────────────────────────────────────────────
def init_db():
    conn = get_conn()
    c = conn.cursor()

    # Create Core Tables Ledger Base
    c.executescript("""
    CREATE TABLE IF NOT EXISTS users (
        id       INTEGER PRIMARY KEY AUTOINCREMENT,
        name     TEXT NOT NULL,
        email    TEXT UNIQUE NOT NULL,
        phone    TEXT,
        password TEXT NOT NULL,
        role     TEXT DEFAULT 'user',
        current_city TEXT,
        current_state TEXT,
        loyalty_points INTEGER DEFAULT 0,
        tier     TEXT DEFAULT 'Silver',
        created  TEXT DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS airports (
        id text PRIMARY KEY,
        name text,
        city text,
        country text,
        lat REAL,
        lon REAL
    );
    CREATE TABLE IF NOT EXISTS airplanes (
        id text PRIMARY KEY,
        model text,
        capacity integer,
        registration text
    );
    CREATE TABLE IF NOT EXISTS flights (
        id              TEXT PRIMARY KEY,
        flight_no       TEXT NOT NULL,
        airline         TEXT NOT NULL,
        source          TEXT NOT NULL,
        destination     TEXT NOT NULL,
        departure_date  TEXT NOT NULL,
        departure_time  TEXT NOT NULL,
        arrival_date    TEXT NOT NULL,
        arrival_time    TEXT NOT NULL,
        duration        TEXT NOT NULL,
        available_seats INTEGER NOT NULL,
        total_seats     INTEGER NOT NULL,
        base_price      REAL NOT NULL,
        aircraft        TEXT,
        gate            TEXT DEFAULT 'TBA',
        crew_id         TEXT,
        status          TEXT DEFAULT 'Upcoming'
    );
    CREATE TABLE IF NOT EXISTS bookings (
        id                INTEGER PRIMARY KEY AUTOINCREMENT,
        pnr               TEXT UNIQUE NOT NULL,
        user_id           INTEGER REFERENCES users(id),
        flight_id         TEXT REFERENCES flights(id),
        passenger_count   INTEGER DEFAULT 1,
        seat_no           TEXT NOT NULL,
        class             TEXT DEFAULT 'Economy',
        amount            REAL NOT NULL,
        status            TEXT DEFAULT 'Confirmed',
        booked_at         TEXT DEFAULT (datetime('now')),
        payment_date      TEXT,
        cancellation_date TEXT,
        refund_amount     REAL DEFAULT 0.0
    );
    CREATE TABLE IF NOT EXISTS payments (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        pnr TEXT,
        method TEXT,
        amount REAL,
        timestamp TEXT
    );
    CREATE TABLE IF NOT EXISTS waiting_list (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        flight_id TEXT REFERENCES flights(id),
        user_id INTEGER REFERENCES users(id),
        queue_pos INTEGER,
        status TEXT DEFAULT 'Waiting',
        created_at TEXT DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS feedback (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        flight_id TEXT REFERENCES flights(id),
        user_id INTEGER REFERENCES users(id),
        rating INTEGER,
        comments TEXT,
        created_at TEXT DEFAULT (datetime('now'))
    );
    CREATE TABLE IF NOT EXISTS notifications (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER,
        title TEXT,
        message TEXT,
        is_read INTEGER DEFAULT 0,
        timestamp DATETIME DEFAULT CURRENT_TIMESTAMP
    );
    """)
    conn.commit()



    # Migration Layer: Ensure existing tables have new columns
    c.execute("PRAGMA table_info(flights)")
    flights_cols = [col[1] for col in c.fetchall()]
    if "total_seats" not in flights_cols:
        c.execute("ALTER TABLE flights ADD COLUMN total_seats INTEGER DEFAULT 0")
        c.execute("UPDATE flights SET total_seats = available_seats")
    if "gate" not in flights_cols:
        c.execute("ALTER TABLE flights ADD COLUMN gate TEXT DEFAULT 'TBA'")
    if "crew_id" not in flights_cols:
        c.execute("ALTER TABLE flights ADD COLUMN crew_id TEXT")

    c.execute("PRAGMA table_info(users)")
    user_cols = [col[1] for col in c.fetchall()]
    if "loyalty_points" not in user_cols:
        c.execute("ALTER TABLE users ADD COLUMN loyalty_points INTEGER DEFAULT 0")
    if "tier" not in user_cols:
        c.execute("ALTER TABLE users ADD COLUMN tier TEXT DEFAULT 'Silver'")
    if "current_city" not in user_cols:
        c.execute("ALTER TABLE users ADD COLUMN current_city TEXT")
    if "current_state" not in user_cols:
        c.execute("ALTER TABLE users ADD COLUMN current_state TEXT")
    
    c.execute("PRAGMA table_info(airports)")
    airport_cols = [col[1] for col in c.fetchall()]
    if "lat" not in airport_cols:
        c.execute("ALTER TABLE airports ADD COLUMN lat REAL")
    if "lon" not in airport_cols:
        c.execute("ALTER TABLE airports ADD COLUMN lon REAL")
    
    conn.commit()

    # Ensure Admin Credentials are always synced with the displayed hint
    c.execute("SELECT id FROM users WHERE email='admin@airline.com'")
    adm = c.fetchone()
    if not adm:
        c.execute("INSERT INTO users(name,email,phone,password,role) VALUES(?,?,?,?,?)",
                  ("Administrator", "admin@airline.com", "9999999999", hash_pw("admin@123"), "admin"))
    else:
        # Update existing admin to match the current seeding rule
        c.execute("UPDATE users SET password=? WHERE email='admin@airline.com'", (hash_pw("admin@123"),))

    # Seed Baseline Airports if completely blank
    c.execute("SELECT COUNT(*) FROM airports")
    if c.fetchone()[0] == 0:
        base_airports = [
            ("DEL001", "Indira Gandhi Int'l", "Delhi", "India", 28.5562, 77.1000),
            ("BOM001", "Chhatrapati Shivaji", "Mumbai", "India", 19.0896, 72.8656),
            ("BLR001", "Kempegowda Int'l", "Bangalore", "India", 13.1986, 77.7066),
            ("HYD001", "Rajiv Gandhi Int'l", "Hyderabad", "India", 17.2403, 78.4294),
            ("MAA001", "Chennai Int'l", "Chennai", "India", 12.9941, 80.1709),
            ("CCU001", "Netaji Subhash Chandra Bose", "Kolkata", "India", 22.6547, 88.4467),
            ("PNQ001", "Pune Airport", "Pune", "India", 18.5822, 73.9197),
            ("AMD001", "Sardar Vallabhbhai Patel", "Ahmedabad", "India", 23.0772, 72.6347),
            ("GOI001", "Dabolim Airport", "Goa", "India", 15.3800, 73.8314),
            ("COK001", "Cochin Int'l", "Kochi", "India", 10.1520, 76.3920),
            ("JAI001", "Jaipur Int'l", "Jaipur", "India", 26.8242, 75.8122),
            ("LKO001", "Chaudhary Charan Singh", "Lucknow", "India", 26.7606, 80.8893),
            ("STV001", "Surat Airport", "Surat", "India", 21.1152, 72.7410),
            ("IXC001", "Chandigarh Int'l", "Chandigarh", "India", 30.6735, 76.7885),
            ("MYK001", "Mysore Airport", "Mysore", "India", 12.2307, 76.6517)
        ]
        c.executemany("INSERT INTO airports VALUES(?,?,?,?,?,?)", base_airports)

    # Seed Baseline Airplanes if completely blank
    c.execute("SELECT COUNT(*) FROM airplanes")
    if c.fetchone()[0] == 0:
        base_planes = [
            ("101", "Airbus A320Neo", 180, "VT-IND"),
            ("102", "Boeing 737 Max", 189, "VT-SPJ"),
            ("103", "Airbus A321Neo", 220, "VT-VTR")
        ]
        c.executemany("INSERT INTO airplanes VALUES(?,?,?,?)", base_planes)

    # 1-Year Automated Excel Dataset Engine Generator Bootstrapper
    c.execute("SELECT COUNT(*) FROM flights")
    if c.fetchone()[0] == 0:
        generate_and_load_excel_dataset(c)

    conn.commit()
    conn.close()
    auto_update_completed_flights()

def generate_and_load_excel_dataset(cursor_obj):
    """Generates thousands of rows tracking a robust, comprehensive 1-year flight schedule inside flights_1year.xlsx."""
    cities = ["Delhi", "Mumbai", "Bangalore", "Hyderabad", "Chennai", "Kolkata", "Pune", "Ahmedabad", "Goa", "Kochi", 
              "Jaipur", "Lucknow", "Patna", "Surat", "Chandigarh", "Guwahati", "Bhubaneswar", "Indore", "Amritsar", "Coimbatore"]
    airlines = ["IndiGo", "Air India", "Akasa Air", "SpiceJet", "Vistara", "AirAsia India"]
    aircrafts = ["Airbus A320", "Boeing 737", "Airbus A321", "Boeing 787"]

    wb = Workbook()
    ws = wb.active
    ws.title = "Flights Schedule"
    
    headers = [
        "Flight Identifier", "Flight Number", "Airline", "Source", "Destination", 
        "Departure Date", "Departure Time", "Arrival Date", "Arrival Time", 
        "Base Price", "Available Seats", "Aircraft"
    ]
    ws.append(headers)

    start_date = datetime.now().date()
    records_batch = []
    id_counter = 100000

    # Enhanced Generation matrix loop to scale choice inventory options across a full year
    for day in range(365):
        current_date = start_date + timedelta(days=day)
        date_str = current_date.strftime("%d/%m/%Y")
        
        # Daily density factor
        for _ in range(15):
            src, dst = random.sample(cities, 2)
            airline = random.choice(airlines)
            ac = random.choice(aircrafts)
            
            f_num = f"{airline[:2].upper()}{random.randint(100, 999)}"
            dep_h = random.randint(0, 23)
            dep_m = random.choice([0, 15, 30, 45])
            dep_time_str = f"{dep_h:02d}:{dep_m:02d}"
            
            dur_hours = random.randint(1, 3)
            dur_mins = random.choice([0, 15, 30, 45])
            
            dep_dt = datetime.combine(current_date, datetime.strptime(dep_time_str, "%H:%M").time())
            arr_dt = dep_dt + timedelta(hours=dur_hours, minutes=dur_mins)
            
            arr_date_str = arr_dt.strftime("%d/%m/%Y")
            arr_time_str = arr_dt.strftime("%H:%M")
            
            base_price = float(random.randint(3500, 11000))
            avail_seats = random.randint(120, 220)
            f_id = f"FL{id_counter}"
            id_counter += 1

            row = [
                f_id, f_num, airline, src, dst, date_str, 
                dep_time_str, arr_date_str, arr_time_str, 
                base_price, avail_seats, ac
            ]
            ws.append(row)
            
            records_batch.append((
                f_id, f_num, airline, src, dst, date_str, 
                dep_time_str, arr_date_str, arr_time_str, 
                f"{dur_hours}h {dur_mins}m", avail_seats, base_price, ac, "Upcoming"
            ))

    # Auto-fit structural grid widths safely inside generated excel backup worksheets
    try:
        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max(max_len + 3, 12)
        wb.save(EXCEL_PATH)
    except Exception:
        pass

    cursor_obj.executemany("""
        INSERT INTO flights (id, flight_no, airline, source, destination, departure_date, 
                             departure_time, arrival_date, arrival_time, duration, available_seats, total_seats, base_price, aircraft, status)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, [(r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[10], r[11], r[12], r[13]) for r in records_batch])

def auto_update_completed_flights():
    """Compares calendar dates and clock cycles to transition flight states dynamically."""
    conn = get_conn()
    c = conn.cursor()
    c.execute("SELECT id, departure_date, departure_time FROM flights WHERE status != 'Cancelled'")
    rows = c.fetchall()
    
    now = datetime.now()
    completed_ids = []
    
    for rid, d_str, t_str in rows:
        try:
            dt = datetime.strptime(f"{d_str} {t_str}", "%d/%m/%Y %H:%M")
            if now > dt:
                completed_ids.append((rid,))
        except ValueError:
            continue
            
    if completed_ids:
        c.executemany("UPDATE flights SET status='Completed' WHERE id=?", completed_ids)
        conn.commit()
    conn.close()

def calculate_dynamic_price(base_price: float, dep_date_str: str) -> float:
    """Increases rates relative to how close the travel date is to the system clock."""
    try:
        dep_date = datetime.strptime(dep_date_str, "%d/%m/%Y").date()
    except ValueError:
        return base_price
        
    days_left = (dep_date - datetime.now().date()).days
     
    if days_left >= 90:
        return base_price                       
    elif 60 <= days_left <= 89:
        return round(base_price * 1.15, 2)      
    elif 30 <= days_left <= 59:
        return round(base_price * 1.35, 2)      
    elif 15 <= days_left <= 29:
        return round(base_price * 1.60, 2)      
    else:
        return round(base_price * 2.00, 2)      

def gen_pnr() -> str:
    return "PNR" + "".join(random.choices(string.digits, k=6))

# ─────────────────────────────────────────────────────────────────────────────
# PDF EXPORTER COMPONENT UTILITIES
# ─────────────────────────────────────────────────────────────────────────────
def generate_ticket_pdf(booking_data: dict, save_path: str):
    if SimpleDocTemplate is None:
        return
    doc = SimpleDocTemplate(save_path, pagesize=A4, leftMargin=1.5*cm, rightMargin=1.5*cm, topMargin=1.5*cm, bottomMargin=1.5*cm)
    styles = getSampleStyleSheet()
    story = []

    # Custom Styles
    title_style = ParagraphStyle("Title", fontSize=26, leading=30, textColor=colors.HexColor("#2563EB"), fontName="Helvetica-Bold", alignment=TA_CENTER)
    header_style = ParagraphStyle("Header", fontSize=14, leading=18, textColor=colors.HexColor("#1D4ED8"), fontName="Helvetica-Bold")
    label_style = ParagraphStyle("Label", fontSize=11, leading=14, textColor=colors.HexColor("#64748B"), fontName="Helvetica-Bold")
    value_style = ParagraphStyle("Value", fontSize=12, leading=16, textColor=colors.HexColor("#0F172A"), fontName="Helvetica")

    # Header section
    story.append(Paragraph("✈ SKYLINE NETWORKS — BOARDING PASS", title_style))
    story.append(Spacer(1, 0.5*cm))
    story.append(Paragraph("<hr/>", styles["Normal"]))
    story.append(Spacer(1, 0.8*cm))

    # Core details grid
    data = [
        [Paragraph("BOOKING IDENTIFIER (PNR)", label_style), Paragraph(f"<b>{booking_data['pnr']}</b>", value_style)],
        [Paragraph("FLIGHT VECTOR ID", label_style), Paragraph(booking_data["flight_no"], value_style)],
        [Paragraph("CABIN CLASS", label_style), Paragraph(booking_data.get("class", "Economy"), value_style)],
        [Paragraph("ALLOCATED SEAT(S)", label_style), Paragraph(booking_data.get("seats", "N/A"), value_style)],
        [Paragraph("PASSENGER DENSITY", label_style), Paragraph(str(booking_data["count"]), value_style)],
        [Spacer(1, 0.2*cm), Spacer(1, 0.2*cm)],
        [Paragraph("DEPARTURE STATION", label_style), Paragraph(booking_data["source"], value_style)],
        [Paragraph("ROUTING DESTINATION", label_style), Paragraph(booking_data["destination"], value_style)],
        [Paragraph("CALENDAR DATE", label_style), Paragraph(booking_data["date"], value_style)],
        [Paragraph("SCHEDULED TIME", label_style), Paragraph(booking_data["time"], value_style)],
        [Spacer(1, 0.2*cm), Spacer(1, 0.2*cm)],
        [Paragraph("TOTAL BILLING AMOUNT", label_style), Paragraph(f"INR {booking_data['amount']}", value_style)],
        [Paragraph("TRANSACTION STATUS", label_style), Paragraph(f"<b>{booking_data['status']}</b>", value_style)]
    ]

    t = Table(data, colWidths=[7*cm, 10*cm])
    t.setStyle(TableStyle([
        ('ALIGN', (0,0), (-1,-1), 'LEFT'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('LINEBELOW', (0,0), (-1,-6), 0.5, colors.HexColor("#E2E8F0")),
        ('LINEBELOW', (0,7), (-1,-1), 0.5, colors.HexColor("#E2E8F0")),
        ('BOTTOMPADDING', (0,0), (-1,-1), 10),
        ('TOPPADDING', (0,0), (-1,-1), 10),
    ]))
    story.append(t)

    # Add QR Code at the bottom right
    qr_data = f"PNR:{booking_data['pnr']}|FLIGHT:{booking_data['flight_no']}|DATE:{booking_data['date']}"
    qr_io = gen_qr_code(qr_data)
    qr_img = Image(qr_io, width=3.5*cm, height=3.5*cm)
    qr_img.hAlign = 'RIGHT'
    story.append(Spacer(1, 1*cm))
    story.append(qr_img)
    story.append(Paragraph("<b>SCAN FOR DIGITAL VERIFICATION</b>", ParagraphStyle("QRLabel", fontSize=8, textColor=colors.HexColor("#2563EB"), alignment=TA_CENTER, leftIndent=12*cm)))
    
    story.append(Spacer(1, 2*cm))
    story.append(Paragraph("<i>* This is a computer-generated document. No physical signature required. structural verified.</i>", 
                           ParagraphStyle("Footer", fontSize=8, alignment=TA_CENTER, textColor=colors.grey)))
    
    doc.build(story)

# ─────────────────────────────────────────────────────────────────────────────
# ORIGINAL AUTHENTICATION LAYERS (FULLY PRESERVED AND UNCHANGED)
# ─────────────────────────────────────────────────────────────────────────────
class AuthWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("✈ Skyline Airlines — Login")
        self.configure(bg=BG)
        self.resizable(False, False)
        self._center(980, 680)
        self._build_ui()

    def _center(self, w, h):
        self.update_idletasks()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

    def _build_ui(self):
        left = tk.Frame(self, bg=ACCENT, width=380)
        left.pack(side="left", fill="y")
        left.pack_propagate(False)

        mid = tk.Frame(left, bg=ACCENT)
        mid.place(relx=0.5, rely=0.5, anchor="center")

        cv = tk.Canvas(mid, width=100, height=100, bg=ACCENT, highlightthickness=0)
        cv.pack(pady=(0, 16))
        cv.create_oval(5, 5, 95, 95, fill="#1D4ED8", outline="#93C5FD", width=3)
        cv.create_text(50, 52, text="✈", fill="white", font=("Segoe UI", 36, "bold"))

        tk.Label(mid, text="SKYLINE", bg=ACCENT, fg="white", font=("Segoe UI", 28, "bold")).pack()
        tk.Label(mid, text="A I R L I N E S", bg=ACCENT, fg="#BFDBFE", font=("Segoe UI", 12, "bold")).pack()

        tk.Frame(mid, bg="#93C5FD", height=2, width=220).pack(pady=18)

        for icon, line in [("✈", "Search & Book Flights"),
                           ("🪑", "Real-time Seat Selection"),
                           ("📥", "Download PDF Ticket"),
                           ("📅", "Dynamic Admin Portal")]:
            r = tk.Frame(mid, bg=ACCENT)
            r.pack(anchor="w", pady=3)
            tk.Label(r, text=f"{icon}  {line}", bg=ACCENT, fg="#E0F2FE", font=("Segoe UI", 11)).pack(side="left")

        right = tk.Frame(self, bg=CARD)
        right.pack(side="right", fill="both", expand=True)

        self._tab_btns = {}
        toggle = tk.Frame(right, bg=BG, height=52)
        toggle.pack(fill="x")
        toggle.pack_propagate(False)

        for key, label in [("login", "🔐  Sign In"), ("register", "📝  Register")]:
            b = tk.Button(toggle, text=label, command=lambda k=key: self._switch_tab(k),
                          font=("Segoe UI", 12, "bold"), relief="flat", bd=0, cursor="hand2", pady=14)
            b.pack(side="left", fill="y", expand=True)
            self._tab_btns[key] = b

        tk.Frame(right, bg=ACCENT, height=3).pack(fill="x")

        self._container = tk.Frame(right, bg=CARD)
        self._container.pack(fill="both", expand=True)

        self.reg_name_var = tk.StringVar()
        self.reg_email_var = tk.StringVar()
        self.reg_phone_var = tk.StringVar()
        self.reg_pw_var = tk.StringVar()
        self.reg_cpw_var = tk.StringVar()

        self.reg_name_var.trace_add("write", self._validate_all_fields)
        self.reg_email_var.trace_add("write", self._validate_all_fields)
        self.reg_phone_var.trace_add("write", self._validate_all_fields)
        self.reg_pw_var.trace_add("write", self._validate_all_fields)
        self.reg_cpw_var.trace_add("write", self._validate_all_fields)

        self.login_email_var = tk.StringVar()
        self.login_pw_var = tk.StringVar()

        self.login_email_var.trace_add("write", self._validate_login_email_realtime)
        self.login_pw_var.trace_add("write", self._validate_login_pw_realtime)

        self._login_frame    = self._build_login_form()
        self._register_frame = self._build_register_form()
        self._switch_tab("login")

    def _switch_tab(self, tab):
        for k, b in self._tab_btns.items():
            b.config(bg=ACCENT if k == tab else BG,
                     fg="white" if k == tab else TEXT_DIM,
                     activebackground=HOVER if k == tab else BG)
        if tab == "login":
            self._register_frame.pack_forget()
            self._login_frame.pack(fill="both", expand=True, padx=50, pady=10)
        else:
            self._login_frame.pack_forget()
            self._register_frame.pack(fill="both", expand=True, padx=50, pady=10)

    def _toggle_visibility(self, entry_field, button_widget):
        if entry_field.cget("show") == "•":
            entry_field.config(show="")
            button_widget.config(text="🙈")
        else:
            entry_field.config(show="•")
            button_widget.config(text="👁")

    def _build_login_form(self):
        f = tk.Frame(self._container, bg=CARD)
        tk.Label(f, text="Welcome Back!", bg=CARD, fg=TEXT, font=("Segoe UI", 20, "bold")).pack(anchor="w", pady=(20, 2))
        tk.Label(f, text="Sign in to manage your flights", bg=CARD, fg=TEXT_DIM, font=("Segoe UI", 10)).pack(anchor="w")
        tk.Frame(f, bg=BORDER, height=1).pack(fill="x", pady=12)

        def v_email_strict(P):
            if len(P) > 30: return False
            for i, char in enumerate(P):
                if i < 4:
                    if not char.isalpha(): return False
            return True
        vcmd_l = (self.register(v_email_strict), "%P")

        tk.Label(f, text="Email Address", bg=CARD, fg=TEXT_DIM, font=("Segoe UI", 9)).pack(anchor="w", pady=(10, 0))
        self.login_email = tk.Entry(f, textvariable=self.login_email_var, font=("Segoe UI", 11), bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", bd=0, highlightthickness=1, highlightbackground=BORDER, highlightcolor=ACCENT, validate="key", validatecommand=vcmd_l)
        self.login_email.pack(fill="x", ipady=9, pady=(3, 0))

        self.login_email_err = tk.Label(f, text="", bg=CARD, fg=DANGER, font=("Segoe UI", 9))
        self.login_email_err.pack(anchor="w", pady=(2, 0))

        tk.Label(f, text="Password", bg=CARD, fg=TEXT_DIM, font=("Segoe UI", 9)).pack(anchor="w", pady=(6, 0))
        pw_row = tk.Frame(f, bg=CARD)
        pw_row.pack(fill="x", pady=(3, 0))

        self.login_pw = tk.Entry(pw_row, textvariable=self.login_pw_var, font=("Segoe UI", 11), bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", bd=0, highlightthickness=1, highlightbackground=BORDER, highlightcolor=ACCENT, show="•")
        self.login_pw.pack(side="left", fill="x", expand=True, ipady=9)

        toggle_btn = tk.Button(pw_row, text="👁", bg=BG, fg=TEXT_DIM, font=("Segoe UI", 11), relief="flat", bd=1, highlightthickness=0, cursor="hand2", activebackground=BG, command=lambda: self._toggle_visibility(self.login_pw, toggle_btn))
        toggle_btn.pack(side="right", padx=(4,0), ipady=6)

        self.login_pw_err = tk.Label(f, text="", bg=CARD, fg=DANGER, font=("Segoe UI", 9))
        self.login_pw_err.pack(anchor="w", pady=(2, 0))

        hint = tk.Frame(f, bg="#1E3A8A", padx=14, pady=10)
        hint.pack(fill="x", pady=(14, 0))
        tk.Label(hint, text="🔑 Default Admin Credentials", bg="#1E3A8A", fg="#93C5FD", font=("Segoe UI", 9, "bold")).pack(anchor="w")
        tk.Label(hint, text="Email: admin@airline.com  |  Password: admin@123", bg="#1E3A8A", fg=TEXT, font=("Segoe UI", 9)).pack(anchor="w", pady=(2, 0))

        self.signin_btn = tk.Button(f, text="Sign In →", command=self._do_login, bg=ACCENT, fg="white", font=("Segoe UI", 13, "bold"), relief="flat", cursor="hand2", activebackground=HOVER, activeforeground="white", pady=12)
        self.signin_btn.pack(fill="x", pady=(24, 0))
        return f

    def _validate_login_email_realtime(self, *_):
        email = self.login_email_var.get().strip()
        if not email:
            self.login_email_err.config(text="")
            return False
        if not validate_email_logic(email):
            self.login_email_err.config(text="❌ Invalid structural formatting (4 letters start, max 30)")
            return False
        else:
            self.login_email_err.config(text="✨ Correct email standard layout structure", fg=SUCCESS)
            return True

    def _validate_login_pw_realtime(self, *_):
        pw = self.login_pw_var.get()
        if not pw:
            self.login_pw_err.config(text="")
            return False
        is_ok, msg, color = validate_password_strength(pw)
        self.login_pw_err.config(text=msg, fg=color)
        return is_ok

    def _build_register_form(self):
        f = tk.Frame(self._container, bg=CARD)
        tk.Label(f, text="Create Account", bg=CARD, fg=TEXT, font=("Segoe UI", 20, "bold")).pack(anchor="w", pady=(16, 2))
        tk.Label(f, text="Join Skyline Airlines today", bg=CARD, fg=TEXT_DIM, font=("Segoe UI", 10)).pack(anchor="w")
        tk.Frame(f, bg=BORDER, height=1).pack(fill="x", pady=10)

        # Name Entry with strict letter-only validation
        vcmd_name = (self.register(lambda P: len(P) <= 30 and all(c.isalpha() or c.isspace() for c in P)), "%P")
        tk.Label(f, text="Full Name (Letters Only)", bg=CARD, fg=TEXT_DIM, font=("Segoe UI", 9)).pack(anchor="w", pady=(4, 0))
        self.reg_name = tk.Entry(f, textvariable=self.reg_name_var, font=("Segoe UI", 11), bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", bd=0, highlightthickness=1, highlightbackground=BORDER, highlightcolor=ACCENT, validate="all", validatecommand=vcmd_name)
        self.reg_name.pack(fill="x", ipady=7, pady=(2, 0))

        # Email Entry
        # Higher-Order Structural Email Constraint Validation Logic
        def v_email_strict(P):
            if len(P) > 30: return False
            for i, char in enumerate(P):
                if i < 4:
                    if not char.isalpha(): return False
            return True

        vcmd_email = (self.register(v_email_strict), "%P")
        tk.Label(f, text="Email Address (4 Letters Start, Max 30)", bg=CARD, fg=TEXT_DIM, font=("Segoe UI", 9)).pack(anchor="w", pady=(4, 0))
        self.reg_email = tk.Entry(f, textvariable=self.reg_email_var, font=("Segoe UI", 11), bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", bd=0, highlightthickness=1, highlightbackground=BORDER, highlightcolor=ACCENT, validate="key", validatecommand=vcmd_email)
        self.reg_email.pack(fill="x", ipady=7, pady=(2, 0))

        # Phone Entry
        tk.Label(f, text="Phone Number", bg=CARD, fg=TEXT_DIM, font=("Segoe UI", 9)).pack(anchor="w", pady=(4, 0))
        phone_row = tk.Frame(f, bg=CARD)
        phone_row.pack(fill="x", pady=(2, 0))

        self.country_var = tk.StringVar(value="+91")
        self.country_var.trace_add("write", self._validate_all_fields)
        country_box = ttk.Combobox(phone_row, textvariable=self.country_var, values=["+91", "+1", "+44", "+61", "+971"], state="readonly", width=6, font=("Segoe UI", 11))
        country_box.pack(side="left", ipady=5, padx=(0, 6))

        vcmd_phone = (self.register(lambda P: (P.isdigit() and len(P) <= 10) or P == ""), "%P")
        self.reg_phone = tk.Entry(phone_row, textvariable=self.reg_phone_var, font=("Segoe UI", 11), bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", bd=0, highlightthickness=1, highlightbackground=BORDER, highlightcolor=ACCENT, validate="key", validatecommand=vcmd_phone)
        self.reg_phone.pack(side="left", fill="x", expand=True, ipady=7)

        # Password Rows with visibility toggles
        vcmd_pw = (self.register(lambda P: len(P) <= 12), "%P")
        r2 = tk.Frame(f, bg=CARD)
        r2.pack(fill="x", pady=(4, 0))
        r2.columnconfigure(0, weight=1)
        r2.columnconfigure(1, weight=1)

        # Password
        tk.Label(r2, text="Password (8-12 chars)", bg=CARD, fg=TEXT_DIM, font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w", padx=(0, 6))
        reg_pw_inner = tk.Frame(r2, bg=BG, highlightthickness=1, highlightbackground=BORDER)
        reg_pw_inner.grid(row=1, column=0, sticky="ew", padx=(0, 6), pady=(2, 0))
        self.reg_pw = tk.Entry(reg_pw_inner, textvariable=self.reg_pw_var, font=("Segoe UI", 11), bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", bd=0, show="•", validate="key", validatecommand=vcmd_pw)
        self.reg_pw.pack(side="left", fill="x", expand=True, ipady=7, padx=2)
        toggle_reg_pw = tk.Button(reg_pw_inner, text="👁", bg=BG, fg=TEXT_DIM, font=("Segoe UI", 10), relief="flat", bd=0, command=lambda: self._toggle_visibility(self.reg_pw, toggle_reg_pw))
        toggle_reg_pw.pack(side="right", padx=2)

        # Confirm Password
        tk.Label(r2, text="Confirm Password", bg=CARD, fg=TEXT_DIM, font=("Segoe UI", 9)).grid(row=0, column=1, sticky="w", padx=(6, 0))
        reg_cpw_inner = tk.Frame(r2, bg=BG, highlightthickness=1, highlightbackground=BORDER)
        reg_cpw_inner.grid(row=1, column=1, sticky="ew", padx=(6, 0), pady=(2, 0))
        self.reg_cpw = tk.Entry(reg_cpw_inner, textvariable=self.reg_cpw_var, font=("Segoe UI", 11), bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", bd=0, show="•", validate="key", validatecommand=vcmd_pw)
        self.reg_cpw.pack(side="left", fill="x", expand=True, ipady=7, padx=2)
        toggle_reg_cpw = tk.Button(reg_cpw_inner, text="👁", bg=BG, fg=TEXT_DIM, font=("Segoe UI", 10), relief="flat", bd=0, command=lambda: self._toggle_visibility(self.reg_cpw, toggle_reg_cpw))
        toggle_reg_cpw.pack(side="right", padx=2)

        self.strength_lbl = tk.Label(f, text="⚠️ Enter values to begin automated security verification checks.", bg=CARD, fg=WARNING, font=("Segoe UI", 9, "italic"), wraplength=420, justify="left")
        self.strength_lbl.pack(anchor="w", pady=(8, 0))

        self.create_btn = tk.Button(f, text="Create Account & Register", command=self._do_register, bg="#b6d7b9", fg="white", font=("Segoe UI", 12, "bold"), relief="flat", state="disabled", pady=10)
        self.create_btn.pack(fill="x", pady=(14, 0))
        return f

    def _evaluate_password_strength(self, password):
        return validate_password_strength(password)

    def _validate_all_fields(self, *_):
        name = self.reg_name_var.get().strip()
        email = self.reg_email_var.get().strip()
        phone = self.reg_phone_var.get().strip()
        pw = self.reg_pw_var.get()
        cpw = self.reg_cpw_var.get()

        if not (name and email and phone and pw and cpw):
            self.strength_lbl.config(text="⚠️ Complete all registration lines.", fg=WARNING)
            self.create_btn.config(state="disabled", bg="#b6d7b9")
            return

        if not validate_full_name(name):
            self.strength_lbl.config(text="❌ Name: 3-30 chars, letters only, each word min 2 letters.", fg=DANGER)
            self.create_btn.config(state="disabled", bg="#b6d7b9")
            return

        if not validate_email_logic(email):
            self.strength_lbl.config(text="❌ Email: 4 letters start, max 30, extensions: .com, .in, .ac", fg=DANGER)
            self.create_btn.config(state="disabled", bg="#b6d7b9")
            return

        if not validate_phone_logic(phone):
            self.strength_lbl.config(text="❌ Phone: Exactly 10 digits.", fg=DANGER)
            self.create_btn.config(state="disabled", bg="#b6d7b9")
            return

        if pw != cpw:
            self.strength_lbl.config(text="❌ Confirmation password mismatch detected.", fg=DANGER)
            self.create_btn.config(state="disabled", bg="#b6d7b9")
            return

        at_least_one_zero = check_zero_pattern(name) or check_zero_pattern(email) or check_zero_pattern(phone) or check_zero_pattern(pw)
        if at_least_one_zero:
            self.strength_lbl.config(text="❌ Fields cannot be exclusively zeros.", fg=DANGER)
            self.create_btn.config(state="disabled", bg="#b6d7b9")
            return

        is_strong, msg, color = self._evaluate_password_strength(pw)
        self.strength_lbl.config(text=msg, fg=color)
        
        if is_strong:
            self.create_btn.config(state="normal", bg=SUCCESS)
        else:
            self.create_btn.config(state="disabled", bg="#b6d7b9")

    def _do_login(self):
        email = self.login_email_var.get().strip()
        pw = self.login_pw_var.get()

        if not email or not pw:
            messagebox.showerror("Error", "All entry fields are required.")
            return

        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT id, name, role FROM users WHERE email=? AND password=?", (email, hash_pw(pw)))
        row = c.fetchone()
        conn.close()

        if row:
            uid, name, role = row
            self.destroy()
            if role == 'admin':
                AdminDashboard(uid, name, role).mainloop()
            else:
                UserDashboard(uid, name, role).mainloop()
        else:
            messagebox.showerror("Login Failed", "Invalid email or matching password combination.")

    def _do_register(self):
        name = self.reg_name_var.get().strip()
        email = self.reg_email_var.get().strip()
        phone = self.country_var.get() + self.reg_phone_var.get().strip()
        pw = self.reg_pw_var.get()

        conn = get_conn()
        c = conn.cursor()
        try:
            c.execute("INSERT INTO users(name,email,phone,password,role) VALUES(?,?,?,?,?)",
                      (name, email, phone, hash_pw(pw), "user"))
            conn.commit()
            messagebox.showinfo("Success", "Account created successfully! Switching viewports back to Sign In menu layer.")
            self.reg_name_var.set("")
            self.reg_email_var.set("")
            self.reg_phone_var.set("")
            self.reg_pw_var.set("")
            self.reg_cpw_var.set("")
            self._switch_tab("login")
        except sqlite3.IntegrityError:
            messagebox.showerror("Conflict", "This electronic identifier email trace is already cataloged on the system registry.")
        finally:
            conn.close()

# ─────────────────────────────────────────────────────────────────────────────
# REUSABLE CUSTOM TREEVIEW LAYOUT BUILDER
# ─────────────────────────────────────────────────────────────────────────────
def make_treeview(parent, columns, heights=12, light=False):
    s = ttk.Style()
    s.theme_use("clam")
    
    # Define styles for both dark and light modes
    bg_color = L_BG if light else CARD
    fg_color = L_TEXT if light else TEXT
    head_bg = L_BORDER if light else BG
    head_fg = L_TEXT if light else TEXT
    
    style_name = "Light.Treeview" if light else "Treeview"
    
    if light:
        s.configure("Light.Treeview", background=L_CARD, foreground=L_TEXT, fieldbackground=L_CARD, borderwidth=0, rowheight=28, font=FONT_BODY)
        s.configure("Light.Treeview.Heading", background=L_BORDER, foreground=L_TEXT, borderwidth=1, font=("Segoe UI", 10, "bold"))
        s.map("Light.Treeview.Heading", background=[('active', "#CBD5E1")], foreground=[('active', L_TEXT)])
        s.map("Light.Treeview", background=[('selected', ACCENT)], foreground=[('selected', "#FFFFFF")])
    else:
        s.configure("Treeview", background=CARD, foreground=TEXT, fieldbackground=CARD, borderwidth=0, rowheight=28, font=FONT_BODY)
        s.configure("Treeview.Heading", background=BG, foreground=TEXT, borderwidth=1, font=("Segoe UI", 10, "bold"))
        s.map("Treeview.Heading", background=[('active', HOVER)], foreground=[('active', TEXT)])
        s.map("Treeview", background=[('selected', ACCENT)], foreground=[('selected', TEXT)])

    f = tk.Frame(parent, bg=bg_color)
    f.pack(fill="both", expand=True, pady=(10,0))

    tv = ttk.Treeview(f, columns=columns, show="headings", height=heights, style=style_name)
    vsb = ttk.Scrollbar(f, orient="vertical", command=tv.yview)
    hsb = ttk.Scrollbar(f, orient="horizontal", command=tv.xview)
    tv.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

    for col in columns:
        tv.heading(col, text=col.replace("_", " "))
        tv.column(col, anchor="center", width=130)

    tv.pack(side="left", fill="both", expand=True)
    vsb.pack(side="right", fill="y")
    hsb.pack(side="bottom", fill="x")
    return tv

# ─────────────────────────────────────────────────────────────────────────────
# ENHANCED USER DASHBOARD MODULE (With Easy, Intuitive Payment Window UI)
# ─────────────────────────────────────────────────────────────────────────────
class UserDashboard(tk.Tk):
    def __init__(self, user_id, name, role):
        super().__init__()
        self.user_id = user_id
        self.user_name = name
        self.user_role = role
        self.title("✈ Skyline Networks — Flight Operations Desk")
        self.geometry("1300x800")
        self.configure(bg=BG)
        self.state("zoomed")

        auto_update_completed_flights()
        
        # Persistent State Loader
        self.current_city = None
        self.current_state = None
        self.location_source = "IP (Default)"
        self.lat = 0
        self.lon = 0
        self.loyalty_points = 0
        self.membership_tier = "Silver"
        self.active_tab = None
        self._load_user_state()

        self._build_layout()
        self._start_realtime_poller()

    def _start_realtime_poller(self):
        self._last_notif_count = 0
        try:
            conn = get_conn(); c = conn.cursor()
            c.execute("SELECT COUNT(*) FROM notifications WHERE user_id=? AND is_read=0", (self.user_id,))
            self._last_notif_count = c.fetchone()[0]
            conn.close()
        except:
            pass
        self._poll_notifications()

    def _poll_notifications(self):
        try:
            conn = get_conn(); c = conn.cursor()
            c.execute("SELECT COUNT(*) FROM notifications WHERE user_id=? AND is_read=0", (self.user_id,))
            current_count = c.fetchone()[0]
            
            if current_count > self._last_notif_count:
                # Fetch all unread notifications ordered from oldest to newest
                c.execute("SELECT id, title, message FROM notifications WHERE user_id=? AND is_read=0 ORDER BY id ASC", (self.user_id,))
                new_notifs = c.fetchall()
                
                for nid, title, msg in new_notifs:
                    messagebox.showinfo(f"📢 Notification: {title}", msg)
                    c.execute("UPDATE notifications SET is_read=1 WHERE id=?", (nid,))
                
                conn.commit()
                self._last_notif_count = 0
                self.refresh_profile_menu()
                if getattr(self, 'active_tab', None) == "notifications":
                    self.load_notifications_view()
            else:
                self._last_notif_count = current_count
            conn.close()
        except:
            pass
        self.after(3000, self._poll_notifications)

    def _load_user_state(self):
        conn = get_conn(); c = conn.cursor()
        c.execute("SELECT current_city, current_state, loyalty_points, tier FROM users WHERE id=?", (self.user_id,))
        row = c.fetchone()
        if row:
            self.current_city, self.current_state, self.loyalty_points, self.membership_tier = row
            if self.current_city: self.location_source = "Database"
        conn.close()



    def _build_layout(self):
        self.nav_frame = tk.Frame(self, bg=CARD, width=280)
        self.nav_frame.pack(side="left", fill="y")
        self.nav_frame.pack_propagate(False)

        self.workspace = tk.Frame(self, bg=BG)
        self.workspace.pack(side="right", fill="both", expand=True, padx=20, pady=20)

        self.refresh_profile_menu()
        self.load_search_flights_view()

    def refresh_profile_menu(self):
        for w in self.nav_frame.winfo_children():
            w.destroy()

        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT email, phone, loyalty_points, tier FROM users WHERE id=?", (self.user_id,))
        u_info = c.fetchone()
        email, phone, points, tier = u_info if u_info else ("N/A", "N/A", 0, "Silver")

        c.execute("SELECT COUNT(*) FROM bookings WHERE user_id=?", (self.user_id,))
        total_bk = c.fetchone()[0]

        c.execute("SELECT COUNT(*) FROM bookings WHERE user_id=? AND status='Cancelled'", (self.user_id,))
        total_cn = c.fetchone()[0]

        c.execute("""
            SELECT COUNT(*) FROM bookings b
            JOIN flights f ON b.flight_id = f.id
            WHERE b.user_id=? AND b.status='Confirmed' AND f.status='Completed'
        """, (self.user_id,))
        total_comp = c.fetchone()[0]
        conn.close()

        p_card = tk.Frame(self.nav_frame, bg=BORDER, padx=14, pady=14)
        p_card.pack(fill="x", padx=10, pady=12)

        tk.Label(p_card, text=f"👤 {self.user_name}", font=FONT_H2, fg=TEXT, bg=BORDER, anchor="w").pack(fill="x")
        tk.Label(p_card, text=f"✉ {email}", font=FONT_SMALL, fg=TEXT_DIM, bg=BORDER, anchor="w").pack(fill="x")
        tk.Label(p_card, text=f"📞 {phone}", font=FONT_SMALL, fg=TEXT_DIM, bg=BORDER, anchor="w").pack(fill="x")

        st_frame = tk.Frame(p_card, bg=BORDER, pady=6)
        st_frame.pack(fill="x")
        tk.Label(st_frame, text=f"Confirmed: {total_bk - total_cn}  |  Cancelled: {total_cn}  |  Trips: {total_comp}", bg=BORDER, fg=SUCCESS, font=FONT_SMALL).pack(anchor="w")

        tier_name, tier_color = get_tier_info(points)
        l_frame = tk.Frame(p_card, bg=BORDER)
        l_frame.pack(fill="x", pady=(2, 0))
        tk.Label(l_frame, text=f"⭐ {tier_name} Member", font=FONT_SMALL, fg=tier_color, bg=BORDER).pack(side="left")
        tk.Label(l_frame, text=f"Points: {points}", font=FONT_SMALL, fg=TEXT_DIM, bg=BORDER).pack(side="right")

        tk.Button(p_card, text="⚙ Edit Profile", command=self._open_profile_edit_dialog, font=FONT_SMALL, fg=ACCENT, bg=BORDER, relief="flat", cursor="hand2").pack(anchor="e")

        self.nav_buttons = {}
        links = [
            ("search", "🔍 Search & Reserve Fleet", self.load_search_flights_view),
            ("bookings", "🎟 My Historical Bookings", self.load_my_bookings_view),
            ("cancel", "❌ Void Reservation Pass", self.load_cancel_booking_view),
            ("notifications", "🔔 System Notifications", self.load_notifications_view)
        ]
        for key, txt, cmd in links:
            btn = tk.Button(self.nav_frame, text=txt, command=cmd, font=FONT_BODY, fg=TEXT, bg="#1E2A4A", relief="flat", bd=0, cursor="hand2", pady=10, activebackground=HOVER, activeforeground="white")
            btn.pack(fill="x", padx=10, pady=4)
            self.nav_buttons[key] = btn
            if key == "notifications":
                conn = get_conn(); c = conn.cursor()
                c.execute("SELECT COUNT(*) FROM notifications WHERE user_id=? AND is_read=0", (self.user_id,))
                count = c.fetchone()[0]
                if count > 0: 
                    btn.config(text=f"🔔 Notifications ({count})", bg=WARNING)
                conn.close()

        if getattr(self, 'active_tab', None):
            self.highlight_tab(self.active_tab)

        logout_box = tk.Frame(self.nav_frame, bg=CARD)
        logout_box.pack(side="bottom", fill="x", padx=10, pady=15)
        tk.Button(logout_box, text="🚪 Logout Session", command=self._logout, font=FONT_BODY, fg=TEXT, bg=DANGER, relief="flat", bd=0, cursor="hand2", pady=10).pack(fill="x")

    def clear_workspace(self):
        for w in self.workspace.winfo_children():
            w.destroy()

    def highlight_tab(self, key):
        self.active_tab = key
        if not hasattr(self, 'nav_buttons'):
            return
        for k, btn in self.nav_buttons.items():
            if k == key:
                btn.config(bg=ACCENT, fg="white", activebackground=ACCENT)
            else:
                if k == "notifications":
                    conn = get_conn(); c = conn.cursor()
                    c.execute("SELECT COUNT(*) FROM notifications WHERE user_id=? AND is_read=0", (self.user_id,))
                    count = c.fetchone()[0]
                    conn.close()
                    if count > 0:
                        btn.config(bg=WARNING, fg="white", activebackground=WARNING)
                        continue
                btn.config(bg="#1E2A4A", fg=TEXT, activebackground=HOVER)

    def _logout(self):
        self.destroy()
        AuthWindow().mainloop()


    def _open_profile_edit_dialog(self):
        # Fetch current data
        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT name, email, phone FROM users WHERE id=?", (self.user_id,))
        name, email, phone = c.fetchone()
        conn.close()

        dialog = tk.Toplevel(self)
        dialog.title("Edit User Profile")
        dialog.geometry("450x650")
        dialog.configure(bg=CARD)
        dialog.transient(self)
        dialog.grab_set()

        tk.Label(dialog, text="👤 UPDATE PROFILE", bg=CARD, fg=TEXT, font=FONT_H1).pack(pady=20)

        # Variables
        v_name = tk.StringVar(value=name)
        v_email = tk.StringVar(value=email)
        v_phone = tk.StringVar(value=phone.replace("+91", "").replace("+1", "").replace("+44", "").replace("+61", "").replace("+971", ""))
        v_pw = tk.StringVar()
        
        # Real-time label
        lbl_msg = tk.Label(dialog, text="Modify your details below.", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL, wraplength=400)
        lbl_msg.pack(pady=5)

        def validate(*_):
            n, e, p, pw = v_name.get().strip(), v_email.get().strip(), v_phone.get().strip(), v_pw.get()
            if not validate_full_name(n):
                lbl_msg.config(text="❌ Name: 3-30 chars, letters only, each word min 2 letters.", fg=DANGER)
                btn_save.config(state="disabled")
                return
            if not validate_email_logic(e):
                lbl_msg.config(text="❌ Email: 4 letters start, max 30, valid TLD.", fg=DANGER)
                btn_save.config(state="disabled")
                return
            if not validate_phone_logic(p):
                lbl_msg.config(text="❌ Phone: Exactly 10 digits.", fg=DANGER)
                btn_save.config(state="disabled")
                return
            if pw:
                is_st, m, c_ = validate_password_strength(pw)
                if not is_st:
                    lbl_msg.config(text=m, fg=c_)
                    btn_save.config(state="disabled")
                    return
            
            lbl_msg.config(text="✨ Details validated. Ready to save.", fg=SUCCESS)
            btn_save.config(state="normal", bg=SUCCESS)

        for label, var in [("Full Name", v_name), ("Email Address", v_email), ("Phone", v_phone)]:
            tk.Label(dialog, text=label, bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).pack(anchor="w", padx=30, pady=(10,0))
            ent = tk.Entry(dialog, textvariable=var, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", highlightthickness=1, highlightbackground=BORDER)
            ent.pack(fill="x", padx=30, pady=2, ipady=6)
            var.trace_add("write", validate)

        tk.Label(dialog, text="New Password (Leave blank to keep current)", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).pack(anchor="w", padx=30, pady=(10,0))
        ent_pw = tk.Entry(dialog, textvariable=v_pw, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", highlightthickness=1, highlightbackground=BORDER, show="•")
        ent_pw.pack(fill="x", padx=30, pady=2, ipady=6)
        v_pw.trace_add("write", validate)

        def save_changes():
            n, e, p, pw = v_name.get().strip(), v_email.get().strip(), v_phone.get().strip(), v_pw.get()
            conn = get_conn()
            c = conn.cursor()
            try:
                if pw:
                    c.execute("UPDATE users SET name=?, email=?, phone=?, password=? WHERE id=?", (n, e, "+91"+p, hash_pw(pw), self.user_id))
                else:
                    c.execute("UPDATE users SET name=?, email=?, phone=? WHERE id=?", (n, e, "+91"+p, self.user_id))
                conn.commit()
                messagebox.showinfo("Success", "Profile updated successfully.")
                self.user_name = n
                dialog.destroy()
                self.refresh_profile_menu()
            except sqlite3.IntegrityError:
                messagebox.showerror("Error", "Email already in use.")
            finally:
                conn.close()

        btn_save = tk.Button(dialog, text="💾 Save Changes", command=save_changes, bg=SUCCESS, fg="white", font=FONT_H2, relief="flat", state="disabled")
        btn_save.pack(fill="x", padx=30, pady=30)
        validate()

    def load_search_flights_view(self):
        self.highlight_tab("search")
        self.clear_workspace()
        title_lbl = tk.Label(self.workspace, text="🔍 Live Schedule Engine Flight Vector Finder Desk", fg=TEXT, bg=BG, font=FONT_TITLE)
        title_lbl.pack(anchor="w", pady=(0, 10))

        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT DISTINCT source FROM flights")
        sources = [r[0] for r in c.fetchall()]
        c.execute("SELECT DISTINCT destination FROM flights")
        destinations = [r[0] for r in c.fetchall()]
        conn.close()

        search_card = tk.Frame(self.workspace, bg=L_BG, padx=14, pady=14, highlightthickness=1, highlightbackground=L_BORDER)
        search_card.pack(fill="x", pady=5)

        self.src_var = tk.StringVar(value=self.current_city or "")
        self.dst_var = tk.StringVar()

        r_container = tk.Frame(search_card, bg=L_BG)
        r_container.pack(fill="x")

        # Source Selection (Dropdown)
        s_box = tk.Frame(r_container, bg=L_BG)
        s_box.pack(side="left", fill="both", expand=True, padx=5)
        tk.Label(s_box, text="Source City", bg=L_BG, fg=L_TEXT, font=FONT_SMALL).pack(anchor="w")
        self.src_combo = ttk.Combobox(s_box, textvariable=self.src_var, values=sources, state="normal", font=FONT_BODY)
        self.src_combo.pack(fill="x", pady=2)

        # Destination Selection (Dropdown)
        d_box = tk.Frame(r_container, bg=L_BG)
        d_box.pack(side="left", fill="both", expand=True, padx=5)
        tk.Label(d_box, text="Destination City", bg=L_BG, fg=L_TEXT, font=FONT_SMALL).pack(anchor="w")
        self.dst_combo = ttk.Combobox(d_box, textvariable=self.dst_var, values=destinations, state="readonly", font=FONT_BODY)
        self.dst_combo.pack(fill="x", pady=2)

        tk.Button(search_card, text="Filter Grid Vectors", command=self._execute_flight_search, bg=ACCENT2, fg="white", font=FONT_BODY, relief="flat", padx=20, cursor="hand2").pack(pady=(10,0))

        # EXACTLY SYNCED COLUMNS MAPPING TO DATABASE TABLES
        self.search_columns = ("Flight_ID", "Flight_No", "Airline", "Source", "Destination", "Departure_Date", "Departure_Time", "Arrival_Date", "Arrival_Time", "Duration", "Available_Seats", "Base_Price", "Aircraft", "Status")
        self.search_tv = make_treeview(self.workspace, self.search_columns, heights=15, light=True)

        action_bar = tk.Frame(self.workspace, bg=BG)
        action_bar.pack(fill="x", pady=14)
        tk.Button(action_bar, text="🎟 Instant Secure Booking Matrix Entry", command=self._open_booking_dialog, bg=SUCCESS, fg="white", font=("Segoe UI", 12, "bold"), relief="flat", cursor="hand2", padx=24, pady=10).pack(side="right")

    def _refresh_active_bookings(self):
        if not hasattr(self, 'booking_tv') or not self.booking_tv.winfo_exists():
            return
        
        for item in self.booking_tv.get_children(): 
            self.booking_tv.delete(item)
        conn = get_conn()
        c = conn.cursor()
        c.execute("""
            SELECT b.pnr, f.flight_no, b.seat_no, b.passenger_count, b.class, b.amount, b.status, f.departure_date, f.departure_time, f.source, f.destination
            FROM bookings b JOIN flights f ON b.flight_id = f.id
            WHERE b.user_id=? AND b.status='Confirmed' ORDER BY b.id DESC
        """, (self.user_id,))
        for r in c.fetchall(): self.booking_tv.insert("", "end", values=r)
        conn.close()

    def _download_selected_ticket(self):
        sel = self.booking_tv.selection()
        if not sel:
            messagebox.showerror("Error", "Please select a booking from the list below.")
            return
        v = self.booking_tv.item(sel[0], "values")
        b_data = {
            "pnr": v[0], "flight_no": v[1], "seats": v[2], "count": v[3],
            "class": v[4], "amount": v[5], "status": v[6], "date": v[7],
            "time": v[8], "source": v[9], "destination": v[10]
        }
        sp = f"Ticket_{v[0]}.pdf"
        generate_ticket_pdf(b_data, sp)
        messagebox.showinfo("Success", f"Ticket downloaded successfully as {sp}.")

    def _open_booking_by_id(self, fid):
        """Programmatic entry point for the booking engine bypass Selection Tree."""
        conn = get_conn(); c = conn.cursor()
        c.execute("SELECT id, flight_no, airline, source, destination, departure_date, departure_time, arrival_date, arrival_time, duration, available_seats, total_seats, base_price, aircraft, status FROM flights WHERE id=?", (fid,))
        f_vals = c.fetchone(); conn.close()
        if not f_vals:
            messagebox.showerror("Fault", f"Flight Vector {fid} not found in system core.")
            return
        self._open_booking_flow_core(f_vals)

    def _open_booking_dialog(self):
        sel = self.search_tv.selection()
        if not sel:
            messagebox.showerror("Selection Error", "Highlight an operational flight row from the ledger schema track first.")
            return
        f_vals = self.search_tv.item(sel[0], "values")
        self._open_booking_flow_core(f_vals)

    def _execute_flight_search(self):
        src = self.src_var.get()
        dst = self.dst_var.get()

        if src == dst and src != "":
            messagebox.showerror("Search Error", "Selection Mismatch: Source and Destination cities cannot be identical.")
            return

        if not src or not dst:
            messagebox.showwarning("Incomplete Fields", "Select both structural source and routing destinations targets first.")
            return

        for item in self.search_tv.get_children():
            self.search_tv.delete(item)

        conn = get_conn()
        c = conn.cursor()
        c.execute("""
            SELECT id, flight_no, airline, source, destination, departure_date, departure_time, 
                   arrival_date, arrival_time, duration, available_seats, base_price, aircraft, status 
            FROM flights WHERE source=? AND destination=? AND status='Upcoming' AND available_seats > 0
        """, (src, dst))
        rows = c.fetchall()
        conn.close()

        for r in rows:
            self.search_tv.insert("", "end", values=r)

    def _open_booking_flow_core(self, f_vals):
        fid, fno, _, src, dst, dep_date, dep_time, _, _, _, _, b_price, _, _ = f_vals[:14]
        computed_dyn = calculate_dynamic_price(float(b_price), dep_date)

        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT loyalty_points FROM users WHERE id=?", (self.user_id,))
        user_points = c.fetchone()[0]
        c.execute("SELECT available_seats FROM flights WHERE id=?", (fid,))
        avail_seats = c.fetchone()[0]
        conn.close()

        max_passengers = min(60, avail_seats)

        dialog = tk.Toplevel(self)
        dialog.title("Secure Payment Clearing Gateway Process")
        dialog.geometry("600x780")
        dialog.configure(bg=CARD)
        dialog.resizable(True, True)
        dialog.grab_set()

        # Center dialog Window
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        dialog.geometry(f"600x780+{(sw-600)//2}+{(sh-780)//2}")

        tk.Label(dialog, text="💳 SECURE CHECKOUT LAYER", bg=CARD, fg=TEXT, font=FONT_H2).pack(pady=10)
        
        box = tk.Frame(dialog, bg=BG, padx=10, pady=10, highlightthickness=1, highlightbackground=BORDER)
        box.pack(fill="x", padx=15, pady=2)

        tk.Label(box, text=f"Route Vector: {src} ➔ {dst}", fg=TEXT, bg=BG, font=FONT_BODY).pack(anchor="w")
        tk.Label(box, text=f"Flight: {fno} ({fid})", fg=TEXT_DIM, bg=BG, font=FONT_SMALL).pack(anchor="w")
        tk.Label(box, text=f"Rate: INR {computed_dyn}", fg=WARNING, bg=BG, font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(2,0))

        tk.Label(dialog, text=f"Number of Traveling Passengers (1-{max_passengers})", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).pack(anchor="w", padx=20, pady=(15, 0))
        
        # Validations constraints injected for Passenger Count Box Entry
        def validate_p_count(P):
            if P == "": return True
            if not P.isdigit(): return False
            if int(P) > max_passengers: return False
            return True

        vcmd_cnt = (dialog.register(validate_p_count), "%P")
        # Choice Row 1
        r1_choices = tk.Frame(dialog, bg=CARD)
        r1_choices.pack(fill="x", padx=15, pady=5)

        # Passengers
        p_frame = tk.Frame(r1_choices, bg=CARD)
        p_frame.pack(side="left", fill="both", expand=True)
        tk.Label(p_frame, text=f"Passengers (1-{max_passengers})", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).pack(anchor="w")
        v_p_count = tk.StringVar(value="1")
        cnt_ent = tk.Entry(p_frame, textvariable=v_p_count, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", highlightthickness=1, highlightbackground=BORDER, validate="key", validatecommand=vcmd_cnt)
        cnt_ent.pack(fill="x", pady=2, ipady=4)

        # Class
        c_frame = tk.Frame(r1_choices, bg=CARD)
        c_frame.pack(side="left", fill="both", expand=True, padx=(10,0))
        tk.Label(c_frame, text="Cabin Class", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).pack(anchor="w")
        class_combo = ttk.Combobox(c_frame, values=["Economy", "Business Class (+150%)"], font=FONT_BODY, state="readonly")
        class_combo.current(0)
        class_combo.pack(fill="x", pady=2)

        # Payment Method
        pay_frame = tk.Frame(dialog, bg=CARD)
        pay_frame.pack(fill="x", padx=15, pady=5)
        tk.Label(pay_frame, text="Payment Method", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).pack(anchor="w")
        pay_combo = ttk.Combobox(pay_frame, values=["Credit Card", "Debit Card", "PhonePe", "Paytm", "UPI", "NetBanking"], state="readonly", font=FONT_BODY)
        pay_combo.current(0)
        pay_combo.pack(fill="x", pady=2)

        lbl_summary = tk.Label(dialog, text="Total: INR --", bg=CARD, fg=SUCCESS, font=FONT_H2)
        lbl_summary.pack(pady=5)

        v_use_points = tk.BooleanVar(value=False)
        if user_points > 0:
            cb_points = tk.Checkbutton(dialog, text=f"Redeem {user_points} Points (Save INR {user_points//10})", 
                                       variable=v_use_points, bg=CARD, fg=TEXT_DIM, selectcolor=BG, activebackground=CARD, font=FONT_SMALL, command=lambda: rec_calc())
            cb_points.pack(pady=2)

        # Seat Selection Matrix
        seat_frame = tk.LabelFrame(dialog, text="💺 Select Your Seats", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL)
        seat_frame.pack(fill="both", expand=True, padx=20, pady=5)

        canvas = tk.Canvas(seat_frame, bg=BG, highlightthickness=0)
        scrolly = tk.Scrollbar(seat_frame, orient="vertical", command=canvas.yview)
        scrollx = tk.Scrollbar(seat_frame, orient="horizontal", command=canvas.xview)
        inner_frame = tk.Frame(canvas, bg=BG)
        
        canvas.create_window((0,0), window=inner_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrolly.set, xscrollcommand=scrollx.set)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrolly.pack(side="right", fill="y")
        scrollx.pack(side="bottom", fill="x")

        selected_seats = []

        def on_seat_click(seat_id, btn):
            try:
                pass_count = int(cnt_ent.get() or 1)
            except ValueError: pass_count = 1

            if seat_id in selected_seats:
                selected_seats.remove(seat_id)
                btn.config(bg=SUCCESS)
            else:
                if len(selected_seats) < pass_count:
                    selected_seats.append(seat_id)
                    btn.config(bg=WARNING)
                else:
                    messagebox.showwarning("Limit Reached", f"You can only select {pass_count} seats.")

        # Fetch booked seats
        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT seat_no FROM bookings WHERE flight_id=? AND status='Confirmed'", (fid,))
        booked_rows = c.fetchall()
        conn.close()
        booked_list = []
        for r in booked_rows:
            booked_list.extend([s.strip() for s in r[0].split(",")])

        # Generate Grid
        rows = 10
        cols = ["A", "B", "C", "", "D", "E", "F"]
        for r in range(1, rows + 1):
            for i, col in enumerate(cols):
                if col == "":
                    tk.Label(inner_frame, text="   ", bg=BG).grid(row=r, column=i)
                    continue
                s_id = f"{r}{col}"
                btn = tk.Button(inner_frame, text=s_id, width=4, font=FONT_SMALL, relief="flat")
                if s_id in booked_list:
                    btn.config(bg=DANGER, state="disabled", fg="white")
                else:
                    btn.config(bg=SUCCESS, fg="white", cursor="hand2", command=lambda s=s_id, b=btn: on_seat_click(s, b))
                btn.grid(row=r, column=i, padx=2, pady=2)

        def update_scroll_region(event):
            canvas.configure(scrollregion=canvas.bbox("all"))
        inner_frame.bind("<Configure>", update_scroll_region)

        def rec_calc(*_):
            try:
                p_c = int(cnt_ent.get() or 1)
            except ValueError:
                p_c = 1
            mult = 2.5 if "Business" in class_combo.get() else 1.0
            subtotal = computed_dyn * p_c * mult
            
            if v_use_points.get():
                discount = user_points // 10
                subtotal = max(0, subtotal - discount)
            
            lbl_summary.config(text=f"Aggregated Billing Total Estimate: INR {round(subtotal, 2)}")

        class_combo.bind("<<ComboboxSelected>>", rec_calc)
        cnt_ent.bind("<KeyRelease>", rec_calc)
        rec_calc()

        def commit_payment_engine():
            try:
                pass_count = int(cnt_ent.get())
                if pass_count <= 0:
                    raise ValueError()
                if pass_count > max_passengers:
                    if avail_seats < 60:
                        messagebox.showerror("Limit Exceeded", f"There are only {avail_seats} seats available on this flight.")
                    else:
                        messagebox.showerror("Limit Exceeded", "You can book at most 60 seats per transaction.")
                    return
                if len(selected_seats) != pass_count:
                    messagebox.showerror("Seat Selection", f"Please select exactly {pass_count} seats on the matrix.")
                    return
                
                p_method = pay_combo.get()
                chosen_cls = "Economy" if "Business" not in class_combo.get() else "Business"
                mult = 2.5 if chosen_cls == "Business" else 1.0
                final_total = computed_dyn * pass_count * mult
                
                points_deducted = 0
                if v_use_points.get():
                    points_deducted = user_points
                    final_total = max(0, final_total - (points_deducted // 10))
                
                final_total = round(final_total, 2)
                seats_str = ", ".join(selected_seats)

                conn = get_conn()
                c = conn.cursor()
                c.execute("SELECT available_seats FROM flights WHERE id=?", (fid,))
                rem_seats = c.fetchone()[0]

                if rem_seats < pass_count:
                    if messagebox.askyesno("Flight Full", f"The flight is full. Would you like to join the Waiting List?"):
                        c.execute("SELECT COUNT(*) FROM waiting_list WHERE flight_id=?", (fid,))
                        q_pos = c.fetchone()[0] + 1
                        c.execute("INSERT INTO waiting_list(flight_id, user_id, queue_pos) VALUES(?,?,?)", (fid, self.user_id, q_pos))
                        conn.commit()
                        messagebox.showinfo("Waiting List", f"Joined successfully! Position: {q_pos}")
                        dialog.destroy()
                        conn.close()
                        return
                    else:
                        conn.close()
                        return

                gen_pnr_str = gen_pnr()

                # Insert Ledger
                c.execute("""
                    INSERT INTO bookings(pnr, user_id, flight_id, passenger_count, seat_no, class, amount, status, payment_date)
                    VALUES(?,?,?,?,?,?,?,'Confirmed', datetime('now'))
                """, (gen_pnr_str, self.user_id, fid, pass_count, seats_str, chosen_cls, final_total))

                c.execute("""
                    INSERT INTO payments(pnr, method, amount, timestamp)
                    VALUES(?,?,?, datetime('now'))
                """, (gen_pnr_str, p_method, final_total))

                c.execute("UPDATE flights SET available_seats = available_seats - ? WHERE id=?", (pass_count, fid))
                
                # Loyalty Points Engine
                if points_deducted > 0:
                    c.execute("UPDATE users SET loyalty_points = loyalty_points - ? WHERE id=?", (points_deducted, self.user_id))

                points_earned = int(final_total * 0.1)
                c.execute("UPDATE users SET loyalty_points = loyalty_points + ? WHERE id=?", (points_earned, self.user_id))
                
                # Tier Recalculation
                c.execute("SELECT loyalty_points FROM users WHERE id=?", (self.user_id,))
                new_pts = c.fetchone()[0]
                new_t, _ = get_tier_info(new_pts)
                c.execute("UPDATE users SET tier=? WHERE id=?", (new_t, self.user_id))
                
                # Transaction ID Simulation
                tx_id = f"TXN{random.randint(100000, 999999)}"
                
                conn.commit()
                conn.close()

                messagebox.showinfo("Success", f"🎉 Flight Booked Successfully!\nPNR: {gen_pnr_str}\nTransaction ID: {tx_id}")
                
                # Insert User notification
                conn = get_conn(); c = conn.cursor()
                c.execute("SELECT flight_no, source, destination, gate FROM flights WHERE id=?", (fid,))
                fi = c.fetchone()
                if fi:
                    msg = f"Your flight {fi[0]} from {fi[1]} to {fi[2]} (Seat: {seats_str}) is confirmed. PNR: {gen_pnr_str}."
                    c.execute("INSERT INTO notifications(user_id, title, message) VALUES(?,?,?)", 
                              (self.user_id, "Flight Booked Successfully", msg))
                conn.commit(); conn.close()
                
                dialog.destroy()
                self._load_user_state() # Refresh local state
                self.refresh_profile_menu()
                self._execute_flight_search()
            except Exception as e:
                messagebox.showerror("Transaction Error", f"System fault during reservation: {str(e)}")

        tk.Button(dialog, text="Confirm & Book Now", command=commit_payment_engine, bg=SUCCESS, fg="white", font=("Segoe UI", 12, "bold"), relief="flat", cursor="hand2", pady=10).pack(fill="x", padx=15, pady=10)

    def load_my_bookings_view(self):
        self.highlight_tab("bookings")
        self.clear_workspace()
        tk.Label(self.workspace, text="🎟 Your historical Ledger Manifest Registry", fg=TEXT, bg=BG, font=FONT_TITLE).pack(anchor="w", pady=(0,10))

        # EXACTLY SYNCED COLUMNS MAPPING TO DATABASE TABLES
        columns = ("PNR", "Flight_No", "Class", "Passengers", "Seat_Nos", "Billing_Amount", "Booking_Status", "Departure_Date", "Departure_Time", "Source", "Destination")
        tv = make_treeview(self.workspace, columns, heights=16)
        
        # Color tags
        tv.tag_configure("Confirmed", foreground=SUCCESS)
        tv.tag_configure("Cancelled", foreground=DANGER)
        tv.tag_configure("Completed", foreground=TEXT_DIM)

        conn = get_conn()
        c = conn.cursor()
        c.execute("""
            SELECT b.pnr, f.flight_no, b.class, b.passenger_count, b.seat_no, b.amount, b.status, f.departure_date, f.departure_time, f.source, f.destination, f.status
            FROM bookings b
            JOIN flights f ON b.flight_id = f.id
            WHERE b.user_id=? ORDER BY b.id DESC
        """, (self.user_id,))
        rows = c.fetchall()
        conn.close()

        for r in rows:
            tag = "Confirmed"
            if r[6] == "Cancelled": tag = "Cancelled"
            elif r[11] == "Completed": tag = "Completed"
            tv.insert("", "end", values=r[:-1], tags=(tag,))

        def download_pdf_ticket():
            sel = tv.selection()
            if not sel:
                messagebox.showerror("Selection Required", "Select a book record row first.")
                return
            v = tv.item(sel[0], "values")
            b_data = {
                "pnr": v[0], "flight_no": v[1], "class": v[2], "count": v[3],
                "seats": v[4], "amount": v[5], "status": v[6], "date": v[7],
                "time": v[8], "source": v[9], "destination": v[10]
            }
            sp = f"Ticket_{v[0]}.pdf"
            generate_ticket_pdf(b_data, sp)
            messagebox.showinfo("Success", f"Ticket {v[0]} exported successfully as {sp}.")

        def open_feedback_dialog():
            sel = tv.selection()
            if not sel:
                messagebox.showwarning("Select Flight", "Select a completed flight to rate.")
                return
            v = tv.item(sel[0], "values")
            pnr, f_no, status = v[0], v[1], v[6]
            
            fid = ""
            conn = get_conn()
            c = conn.cursor()
            c.execute("SELECT flight_id FROM bookings WHERE pnr=?", (pnr,))
            fid_row = c.fetchone()
            if not fid_row:
                conn.close()
                return
            fid = fid_row[0]
            
            c.execute("SELECT id FROM feedback WHERE flight_id=? AND user_id=?", (fid, self.user_id))
            if c.fetchone():
                messagebox.showinfo("Already Rated", "You have already shared feedback for this flight.")
                conn.close()
                return
            conn.close()

            f_dialog = tk.Toplevel(self)
            f_dialog.title("Share Your Feedback")
            f_dialog.geometry("450x450")
            f_dialog.configure(bg=CARD)
            
            tk.Label(f_dialog, text=f"Rate Flight: {f_no}", font=FONT_H2, bg=CARD, fg=TEXT).pack(pady=10)
            
            v_rating = tk.IntVar(value=5)
            tk.Label(f_dialog, text="Satisfaction Rating (1-5 ⭐):", bg=CARD, fg=TEXT_DIM).pack()
            tk.Scale(f_dialog, from_=1, to=5, variable=v_rating, orient="horizontal", bg=CARD, fg=TEXT, highlightthickness=0).pack(fill="x", padx=40)
            
            tk.Label(f_dialog, text="Describe your experience:", bg=CARD, fg=TEXT_DIM).pack(pady=(10,0))
            t_comment = tk.Text(f_dialog, height=5, bg=BG, fg=TEXT, insertbackground=TEXT, font=FONT_BODY)
            t_comment.pack(padx=20, pady=5)

            def submit_feedback():
                if v_rating.get() < 1: return
                conn = get_conn()
                c = conn.cursor()
                c.execute("INSERT INTO feedback(flight_id, user_id, rating, comments) VALUES(?,?,?,?)",
                          (fid, self.user_id, v_rating.get(), t_comment.get("1.0", "end-1c")))
                conn.commit()
                conn.close()
                messagebox.showinfo("Thank You", "Your feedback has been recorded!")
                f_dialog.destroy()

            tk.Button(f_dialog, text="Submit Feedback →", command=submit_feedback, bg=SUCCESS, fg="white", font=FONT_BODY, relief="flat", pady=10).pack(fill="x", padx=40, pady=20)

        f_bar = tk.Frame(self.workspace, bg=BG)
        f_bar.pack(fill="x", pady=10)
        tk.Button(f_bar, text="📥 Download PDF Ticket", command=download_pdf_ticket, bg=ACCENT, fg="white", font=FONT_BODY, relief="flat", cursor="hand2", padx=20, pady=8).pack(side="right")
        tk.Button(f_bar, text="⭐ Rate Experience", command=open_feedback_dialog, bg=ACCENT2, fg="white", font=FONT_BODY, relief="flat", cursor="hand2", padx=20, pady=8).pack(side="left")

    def load_cancel_booking_view(self):
        self.highlight_tab("cancel")
        self.clear_workspace()
        tk.Label(self.workspace, text="❌ Request Void Reservation Pass & Refund Management Protocol Desk", fg=TEXT, bg=BG, font=FONT_TITLE).pack(anchor="w", pady=(0,10))

        cancel_panel = tk.Frame(self.workspace, bg=CARD, padx=20, pady=20, highlightthickness=1, highlightbackground=BORDER)
        cancel_panel.pack(fill="x", pady=10)

        tk.Label(cancel_panel, text="Enter 9-character Alpha-Numeric PNR to Cancel:", bg=CARD, fg=TEXT_DIM, font=FONT_BODY).pack(anchor="w")
        
        v_pnr = tk.StringVar()
        def v_pnr_cmd(P):
            if P == "": return True
            if len(P) > 9: return False
            return True
        vcmd = (self.register(v_pnr_cmd), "%P")

        ent_pnr = tk.Entry(cancel_panel, textvariable=v_pnr, font=FONT_TITLE, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", highlightthickness=1, highlightbackground=BORDER, validate="key", validatecommand=vcmd)
        ent_pnr.pack(fill="x", pady=10, ipady=10)

        def do_cancel():
            pnr_val = v_pnr.get().strip().upper()
            if not validate_pnr_logic(pnr_val):
                messagebox.showerror("Invalid PNR", "Please enter a valid 9-character Alphanumeric PNR (cannot be all zeros).")
                return

            conn = get_conn()
            c = conn.cursor()
            c.execute("""
                SELECT b.amount, b.passenger_count, b.flight_id, b.status, f.departure_date 
                FROM bookings b JOIN flights f ON b.flight_id = f.id 
                WHERE b.pnr=? AND b.user_id=?
            """, (pnr_val, self.user_id))
            row = c.fetchone()
            
            if not row:
                messagebox.showerror("Not Found", "No booking found with this PNR in your account.")
                conn.close()
                return
            
            amt, p_cnt, fid, status, dep_date_str = row
            if status == "Cancelled":
                messagebox.showwarning("Already Cancelled", "This booking is already cancelled.")
                conn.close()
                return

            try:
                dep_date = datetime.strptime(dep_date_str, "%d/%m/%Y").date()
                if datetime.now().date() >= dep_date:
                    messagebox.showerror("Error", "Cancellations are not allowed on or after the departure date.")
                    conn.close()
                    return
            except ValueError: pass

            if messagebox.askyesno("Confirm Cancellation", f"Cancel PNR {pnr_val}? (15% fee applies)"):
                refund = round(float(amt) * 0.85, 2)
                c.execute("UPDATE bookings SET status='Cancelled', cancellation_date=datetime('now'), refund_amount=? WHERE pnr=?", (refund, pnr_val))
                
                # Automated Waiting List Promotion Engine
                c.execute("SELECT user_id, id FROM waiting_list WHERE flight_id=? AND status='Waiting' ORDER BY queue_pos LIMIT 1", (fid,))
                next_in_line = c.fetchone()
                
                if next_in_line:
                    next_user_id, wait_id = next_in_line
                    # Auto-promote (In a real system, we'd notify them to pay, here we simulate promotion)
                    c.execute("UPDATE waiting_list SET status='Promoted' WHERE id=?", (wait_id,))
                    # Generate notification
                    c.execute("INSERT INTO notifications(user_id, title, message) VALUES(?,?,?)", 
                              (next_user_id, "Flight Seat Available", f"Good news! You have been promoted from the waiting list for Flight {fid}. Your seat is now reserved."))
                else:
                    c.execute("UPDATE flights SET available_seats = available_seats + ? WHERE id=?", (p_cnt, fid))
                
                conn.commit()
                messagebox.showinfo("Success", f"PNR {pnr_val} Voided. Refund: INR {refund}")
                self.refresh_profile_menu()
                self._load_user_state() # Refresh loyalty if any
                v_pnr.set("")

            conn.close()

        tk.Button(cancel_panel, text="💥 Execute Void Transaction", command=do_cancel, bg=DANGER, fg="white", font=FONT_H2, relief="flat", cursor="hand2", pady=12).pack(fill="x", pady=10)

        # --- Integrated Active Reservations for Selection ---
        tk.Frame(self.workspace, bg=BORDER, height=1).pack(fill="x", pady=20)
        tk.Label(self.workspace, text="📋 YOUR ACTIVE RESERVATIONS (Select to Auto-Fill PNR)", fg=TEXT, bg=BG, font=FONT_H1).pack(anchor="w")
        
        self.booking_columns = ("PNR", "Flight", "Seats", "Count", "Class", "Total", "Status", "Date", "Time", "Src", "Dst")
        self.booking_tv = make_treeview(self.workspace, self.booking_columns, heights=10)
        
        def on_booking_select(_):
            sel = self.booking_tv.selection()
            if sel:
                v = self.booking_tv.item(sel[0], "values")
                v_pnr.set(v[0])

        self.booking_tv.bind("<<TreeviewSelect>>", on_booking_select)
        self._refresh_active_bookings()

        b_bar = tk.Frame(self.workspace, bg=BG)
        b_bar.pack(fill="x", pady=10)
        tk.Button(b_bar, text="📥 Download PDF Ticket", command=self._download_selected_ticket, bg=ACCENT, fg="white", font=FONT_SMALL, relief="flat", cursor="hand2", padx=15).pack(side="left")

    def load_notifications_view(self):
        self.highlight_tab("notifications")
        self.clear_workspace()
        tk.Label(self.workspace, text="🔔 System Notifications Dashboard", fg=TEXT, bg=BG, font=FONT_TITLE).pack(anchor="w", pady=(0,10))

        # Columns mapping to the notifications table
        columns = ("ID", "Title", "Message", "Timestamp")
        tv = make_treeview(self.workspace, columns, heights=16, light=True)

        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT id, title, message, timestamp FROM notifications WHERE user_id=? ORDER BY timestamp DESC", (self.user_id,))
        rows = c.fetchall()
        c.execute("UPDATE notifications SET is_read=1 WHERE user_id=?", (self.user_id,))
        conn.commit()
        conn.close()

        for r in rows:
            tv.insert("", "end", values=r)

        self.refresh_profile_menu()


# ─────────────────────────────────────────────────────────────────────────────
# ENTERPRISE DYNAMIC CORE ADMINISTRATOR DASHBOARD
# ─────────────────────────────────────────────────────────────────────────────
class AdminDashboard(tk.Tk):
    def __init__(self, user_id, name, role):
        super().__init__()
        self.user_id = user_id
        self.user_name = name
        self.user_role = role
        self.title("✈ Skyline Networks Enterprise Framework Core — HQ Operations Room")
        self.geometry("1300x800")
        self.configure(bg=BG)
        self.state("zoomed")

        self._build_layout()
        self.update_analytics_data()

    def _build_layout(self):
        self.nav = tk.Frame(self, bg=CARD, width=280)
        self.nav.pack(side="left", fill="y")
        self.nav.pack_propagate(False)

        self.workspace = tk.Frame(self, bg=BG)
        self.workspace.pack(side="right", fill="both", expand=True, padx=20, pady=20)

        # Header Badge Control (clickable to load/highlight dashboard analytics)
        h_badge = tk.Frame(self.nav, bg=ACCENT2, padx=14, pady=14, cursor="hand2")
        h_badge.pack(fill="x", padx=10, pady=15)
        lbl1 = tk.Label(h_badge, text="🔒 MASTER ROOT CONSOLE", font=("Segoe UI", 11, "bold"), fg=TEXT, bg=ACCENT2, cursor="hand2")
        lbl1.pack(anchor="w")
        lbl2 = tk.Label(h_badge, text=f"Admin: {self.user_name}", font=FONT_SMALL, fg="#E9D5FF", bg=ACCENT2, cursor="hand2")
        lbl2.pack(anchor="w")

        h_badge.bind("<Button-1>", lambda event: self.load_analytics())
        lbl1.bind("<Button-1>", lambda event: self.load_analytics())
        lbl2.bind("<Button-1>", lambda event: self.load_analytics())

        self.nav_buttons = {}
        menus = [
            ("analytics", "📊 Analytical Matrix Charts", self.load_analytics),
            ("flights", "✈ Schedule New Flight Vector", self.load_flight_manager),
            ("airports", "🏢 Manage Airport Hubs", self.load_airport_manager),
            ("users", "👥 Registered Client Database", self.load_user_registry),
            ("bookings", "🎟 Booked Flights Directory", self.load_bookings_directory)
        ]
        for key, txt, cmd in menus:
            btn = tk.Button(self.nav, text=txt, command=cmd, font=FONT_BODY, fg=TEXT, bg="#1E2A4A", relief="flat", bd=0, cursor="hand2", pady=11, activebackground=HOVER, activeforeground="white")
            btn.pack(fill="x", padx=10, pady=4)
            self.nav_buttons[key] = btn

        logout_box = tk.Frame(self.nav, bg=CARD)
        logout_box.pack(side="bottom", fill="x", padx=10, pady=15)
        tk.Button(logout_box, text="🚪 Close HQ Core Workspace Session", command=self._logout, font=FONT_BODY, fg=TEXT, bg=DANGER, relief="flat", bd=0, cursor="hand2", pady=10).pack(fill="x")

        self.load_analytics()

    def clear_workspace(self):
        for w in self.workspace.winfo_children(): w.destroy()

    def _logout(self):
        self.destroy()
        AuthWindow().mainloop()

    def highlight_tab(self, key):
        self.active_tab = key
        self._currently_editing_flight_id = None
        if not hasattr(self, 'nav_buttons'):
            return
        for k, btn in self.nav_buttons.items():
            if k == key:
                btn.config(bg=ACCENT, fg="white", activebackground=ACCENT)
            else:
                btn.config(bg="#1E2A4A", fg=TEXT, activebackground=HOVER)

    def update_analytics_data(self):
        if not hasattr(self, 'active_tab') or self.active_tab != "analytics":
            self.after(3000, self.update_analytics_data)
            return

        try:
            conn = get_conn(); c = conn.cursor()
            auto_update_completed_flights()

            # 1. Active bookings (Confirmed)
            c.execute("SELECT COUNT(*) FROM bookings WHERE status='Confirmed'")
            t_bk = c.fetchone()[0]

            # 2. Cancelled bookings
            c.execute("SELECT COUNT(*) FROM bookings WHERE status='Cancelled'")
            t_can = c.fetchone()[0]

            # 3. Active Gross Pay (Confirmed bookings revenue)
            c.execute("SELECT TOTAL(amount) FROM bookings WHERE status='Confirmed'")
            t_rev = c.fetchone()[0]

            # 4. Cancelled Gross Pay (Refunded booking amount)
            c.execute("SELECT TOTAL(amount) FROM bookings WHERE status='Cancelled'")
            t_can_pay = c.fetchone()[0]

            # 5. Completed flights
            c.execute("SELECT COUNT(*) FROM flights WHERE status='Completed'")
            t_comp = c.fetchone()[0]

            if hasattr(self, '_stat_labels'):
                self._stat_labels["reservations"].config(text=str(t_bk))
                self._stat_labels["cancelled_bookings"].config(text=str(t_can))
                self._stat_labels["revenue"].config(text=f"₹{t_rev:,.2f}")
                self._stat_labels["cancelled_pay"].config(text=f"₹{t_can_pay:,.2f}")
                self._stat_labels["completed"].config(text=str(t_comp))

            if plt is not None and hasattr(self, '_fig_axes'):
                fig, ax1, ax2, ax3, canvas = self._fig_axes
                ax1.clear()
                ax2.clear()
                ax3.clear()

                # Graph 1: Booking Status Breakdown (Confirmed vs Cancelled)
                labels = ['Confirmed', 'Cancelled']
                sizes = [t_bk, t_can]
                pie_data = [(l, s) for l, s in zip(labels, sizes) if s > 0]
                if pie_data:
                    ax1.pie([x[1] for x in pie_data], labels=[x[0] for x in pie_data], colors=["#10B981", "#EF4444"], autopct='%1.1f%%', textprops={'color': TEXT})
                else:
                    ax1.text(0.5, 0.5, "No bookings recorded yet", color=TEXT, ha="center", va="center")
                ax1.set_title("Real-Time Booking Breakdown", color=TEXT)
                ax1.set_facecolor(CARD)

                # Graph 2: Daily Booking Volume Trends (Timeline / Which day has more bookings)
                c.execute("""
                    SELECT DATE(booked_at) as b_day, COUNT(id) 
                    FROM bookings 
                    WHERE status='Confirmed' 
                    GROUP BY b_day 
                    ORDER BY b_day DESC 
                    LIMIT 7
                """)
                res2 = c.fetchall()
                if res2:
                    res2.reverse() # chronological
                    days = []
                    for x in res2:
                        try:
                            day_formatted = datetime.strptime(x[0], "%Y-%m-%d").strftime("%d %b")
                        except (ValueError, TypeError):
                            day_formatted = str(x[0])
                        days.append(day_formatted)
                    counts = [x[1] for x in res2]
                    ax2.bar(days, counts, color=["#A78BFA", "#EC4899"])
                ax2.set_title("Daily Booking Creation Trends", color=TEXT)
                ax2.set_facecolor(CARD)
                ax2.tick_params(colors=TEXT)
                for spine in ax2.spines.values():
                    spine.set_color(BORDER)

                # Graph 3: Flight Status Breakdown (Upcoming vs Completed vs Cancelled)
                c.execute("""
                    SELECT status, COUNT(*) 
                    FROM flights 
                    GROUP BY status
                """)
                res_f = c.fetchall()
                f_status_map = {x[0]: x[1] for x in res_f}
                categories = ['Upcoming', 'Completed', 'Cancelled']
                counts = [f_status_map.get(cat, 0) for cat in categories]
                
                ax3.bar(categories, counts, color=["#2563EB", "#10B981", "#EF4444"])
                ax3.set_title("Flight Status Summary", color=TEXT)
                ax3.set_facecolor(CARD)
                ax3.tick_params(colors=TEXT)
                for spine in ax3.spines.values():
                    spine.set_color(BORDER)

                fig.tight_layout(pad=3.0)
                fig.subplots_adjust(wspace=0.45)
                canvas.draw()
            conn.close()
        except Exception as e:
            print("Error updating analytics:", e)

        self.after(3000, self.update_analytics_data)

    def load_analytics(self):
        self.highlight_tab("analytics")
        self.clear_workspace()
        tk.Label(self.workspace, text="📊 Real-Time Operations Analytics Matrix", fg=TEXT, bg=BG, font=FONT_TITLE).pack(anchor="w", pady=(0,10))

        auto_update_completed_flights()

        conn = get_conn(); c = conn.cursor()
        c.execute("SELECT COUNT(*) FROM bookings WHERE status='Confirmed'")
        t_bk = c.fetchone()[0]
        c.execute("SELECT COUNT(*) FROM bookings WHERE status='Cancelled'")
        t_can = c.fetchone()[0]
        c.execute("SELECT TOTAL(amount) FROM bookings WHERE status='Confirmed'")
        t_rev = c.fetchone()[0]
        c.execute("SELECT TOTAL(amount) FROM bookings WHERE status='Cancelled'")
        t_can_pay = c.fetchone()[0]
        c.execute("SELECT COUNT(*) FROM flights WHERE status='Completed'")
        t_comp = c.fetchone()[0]

        stats_frame = tk.Frame(self.workspace, bg=BG)
        stats_frame.pack(fill="x", pady=10)
        
        self._stat_labels = {}
        
        card_definitions = [
            ("ACTIVE RESERVATIONS", "reservations", SUCCESS),
            ("CANCELLED RESERVATIONS", "cancelled_bookings", DANGER),
            ("GROSS REVENUE (INR)", "revenue", WARNING),
            ("CANCELLED PAY (INR)", "cancelled_pay", ACCENT2),
            ("FLIGHTS COMPLETED", "completed", TEXT_DIM)
        ]
        
        values = {
            "reservations": str(t_bk),
            "cancelled_bookings": str(t_can),
            "revenue": f"₹{t_rev:,.2f}",
            "cancelled_pay": f"₹{t_can_pay:,.2f}",
            "completed": str(t_comp)
        }
        
        for title, key, color in card_definitions:
            b = tk.Frame(stats_frame, bg=CARD, padx=16, pady=16, highlightthickness=1, highlightbackground=BORDER)
            b.pack(side="left", fill="x", expand=True, padx=6)
            tk.Label(b, text=title, font=FONT_SMALL, fg=TEXT_DIM, bg=CARD).pack(anchor="w")
            lbl_val = tk.Label(b, text=values[key], font=("Segoe UI", 20, "bold"), fg=color, bg=CARD)
            lbl_val.pack(anchor="w", pady=(4,0))
            self._stat_labels[key] = lbl_val

        if plt is None:
            conn.close(); return

        chart_container = tk.Frame(self.workspace, bg=CARD, highlightthickness=1, highlightbackground=BORDER)
        chart_container.pack(fill="both", expand=True, pady=15)
        fig, (ax1, ax2, ax3) = plt.subplots(1, 3, figsize=(12.5, 4.2), facecolor=CARD)
        
        # Graph 1: Booking Status Breakdown (Confirmed vs Cancelled)
        labels = ['Confirmed', 'Cancelled']
        sizes = [t_bk, t_can]
        pie_data = [(l, s) for l, s in zip(labels, sizes) if s > 0]
        if pie_data:
            ax1.pie([x[1] for x in pie_data], labels=[x[0] for x in pie_data], colors=["#10B981", "#EF4444"], autopct='%1.1f%%', textprops={'color': TEXT})
        else:
            ax1.text(0.5, 0.5, "No bookings recorded yet", color=TEXT, ha="center", va="center")
        ax1.set_title("Real-Time Booking Breakdown", color=TEXT)
        ax1.set_facecolor(CARD)

        # Graph 2: Daily Booking Volume Trends (Timeline / Which day has more bookings)
        c.execute("""
            SELECT DATE(booked_at) as b_day, COUNT(id) 
            FROM bookings 
            WHERE status='Confirmed' 
            GROUP BY b_day 
            ORDER BY b_day DESC 
            LIMIT 7
        """)
        res2 = c.fetchall()
        if res2:
            res2.reverse() # chronological
            days = []
            for x in res2:
                try:
                    day_formatted = datetime.strptime(x[0], "%Y-%m-%d").strftime("%d %b")
                except (ValueError, TypeError):
                    day_formatted = str(x[0])
                days.append(day_formatted)
            counts = [x[1] for x in res2]
            ax2.bar(days, counts, color=["#A78BFA", "#EC4899"])
        ax2.set_title("Daily Booking Creation Trends", color=TEXT)
        ax2.set_facecolor(CARD)
        ax2.tick_params(colors=TEXT)
        for spine in ax2.spines.values():
            spine.set_color(BORDER)

        # Graph 3: Flight Status Summary (Upcoming vs Completed vs Cancelled)
        c.execute("""
            SELECT status, COUNT(*) 
            FROM flights 
            GROUP BY status
        """)
        res_f = c.fetchall()
        f_status_map = {x[0]: x[1] for x in res_f}
        categories = ['Upcoming', 'Completed', 'Cancelled']
        counts = [f_status_map.get(cat, 0) for cat in categories]
        
        ax3.bar(categories, counts, color=["#2563EB", "#10B981", "#EF4444"])
        ax3.set_title("Flight Status Summary", color=TEXT)
        ax3.set_facecolor(CARD)
        ax3.tick_params(colors=TEXT)
        for spine in ax3.spines.values():
            spine.set_color(BORDER)
        
        fig.tight_layout(pad=3.0)
        fig.subplots_adjust(wspace=0.45)
        canvas = FigureCanvasTkAgg(fig, master=chart_container)
        canvas.draw(); canvas.get_tk_widget().pack(fill="both", expand=True)
        self._fig_axes = (fig, ax1, ax2, ax3, canvas)
        conn.close()

    def load_operational_manager(self):
        self.highlight_tab("operational")
        self.clear_workspace()
        tk.Label(self.workspace, text="🕹 MASTER OPERATIONAL CONTROL CENTER", fg=TEXT, bg=BG, font=FONT_TITLE).pack(anchor="w", pady=(0,10))
        
        # Operational Ledger View
        columns = ("Flight_ID", "Flight_Number", "Airline", "Departure", "Arrival", "Status", "Gate", "Crew", "Seats_Taken", "Aircraft_Capacity", "Available_Seats", "Revenue")
        tv = make_treeview(self.workspace, columns, heights=10)
        tv.master.pack_configure(expand=False)
        
        # Configure columns custom widths for neat layout
        custom_widths = {
            "Flight_ID": 90,
            "Flight_Number": 100,
            "Airline": 120,
            "Departure": 100,
            "Arrival": 100,
            "Status": 110,
            "Gate": 70,
            "Crew": 120,
            "Seats_Taken": 90,
            "Aircraft_Capacity": 120,
            "Available_Seats": 120,
            "Revenue": 110
        }
        for col, w in custom_widths.items():
            tv.column(col, width=w)

        def refresh_ops():
            sel = tv.selection()
            selected_id = tv.item(sel[0])['values'][0] if sel else None

            # Unbind listener so automatic updates do not trigger selection event
            tv.unbind("<<TreeviewSelect>>")

            tv.delete(*tv.get_children())
            conn = get_conn(); c = conn.cursor()
            c.execute("""
                SELECT f.id, f.flight_no, f.airline, f.source, f.destination, f.status, f.gate, f.crew_id,
                       (SELECT COUNT(*) FROM bookings WHERE flight_id = f.id AND status = 'Confirmed') as seats_taken,
                       f.total_seats,
                       (f.total_seats - (SELECT COUNT(*) FROM bookings WHERE flight_id = f.id AND status = 'Confirmed')) as avail_seats,
                       (SELECT TOTAL(amount) FROM bookings WHERE flight_id = f.id AND status = 'Confirmed') as rev
                FROM flights f
            """)
            for r in c.fetchall():
                f_id = r[0] if r[0] is not None else ""
                f_no = r[1] if r[1] is not None else ""
                airline = r[2] if r[2] is not None else ""
                src = r[3] if r[3] is not None else ""
                dst = r[4] if r[4] is not None else ""
                status = r[5] if r[5] is not None else "Upcoming"
                gate = r[6] if r[6] is not None else "TBA"
                crew = r[7] if r[7] is not None else "Unassigned"
                seats_taken = r[8] if r[8] is not None else 0
                capacity = r[9] if r[9] is not None else 0
                avail_seats = r[10] if r[10] is not None else 0
                revenue = r[11] if r[11] is not None else 0.0

                if str(crew).strip() == "":
                    crew = "Unassigned"
                if str(gate).strip() == "":
                    gate = "TBA"

                tv.insert("", "end", values=(
                    f_id, f_no, airline, src, dst, status, gate, crew,
                    seats_taken, capacity, avail_seats, f"₹{revenue:,.2f}"
                ))
            conn.close()

            if selected_id:
                for child in tv.get_children():
                    if tv.item(child)['values'][0] == selected_id:
                        tv.selection_set(child)
                        tv.focus(child)
                        break

            # Force all pending selection events to process while unbound, then restore
            tv.update_idletasks()
            tv.bind("<<TreeviewSelect>>", on_select)

        refresh_ops()

        # Control Panel
        cp = tk.Frame(self.workspace, bg=CARD, padx=20, pady=20, highlightthickness=1, highlightbackground=BORDER)
        cp.pack(fill="x", pady=20)
        
        row1 = tk.Frame(cp, bg=CARD)
        row1.pack(fill="x")
        
        # Gate and Crew ID real-time validation definitions
        def validate_gate_input(P):
            if P.upper() in ("", "T", "TB", "TBA"):
                return True
            if len(P) > 2:
                return False
            if len(P) == 1:
                return P.isalpha()
            if len(P) == 2:
                return P[0].isalpha() and P[1].isdigit()
            return True
        v_gate = (self.register(validate_gate_input), "%P")

        def validate_crew_input(P):
            p_up = P.upper()
            prefixes = ("", "U", "UN", "UNA", "UNAS", "UNASS", "UNASSI", "UNASSIG", "UNASSIGN", "UNASSIGNE", "UNASSIGNED")
            if p_up in prefixes:
                return True
            if len(P) > 4:
                return False
            letters = sum(1 for c in P if c.isalpha())
            digits = sum(1 for c in P if c.isdigit())
            others = sum(1 for c in P if not (c.isalpha() or c.isdigit()))
            if others > 0:
                return False
            if letters > 1:
                return False
            if digits > 3:
                return False
            return True
        v_crew = (self.register(validate_crew_input), "%P")

        tk.Label(row1, text="GATE:", bg=CARD, fg=TEXT_DIM).pack(side="left", padx=(0,5))
        gate_ent = tk.Entry(row1, width=8, font=FONT_BODY, bg=BG, fg=TEXT, relief="flat", validate="key", validatecommand=v_gate)
        gate_ent.pack(side="left", padx=(0,15))
        
        tk.Label(row1, text="CREW ID:", bg=CARD, fg=TEXT_DIM).pack(side="left", padx=(0,5))
        crew_ent = tk.Entry(row1, width=15, font=FONT_BODY, bg=BG, fg=TEXT, relief="flat", validate="key", validatecommand=v_crew)
        crew_ent.pack(side="left", padx=(0,15))
        
        tk.Label(row1, text="STATUS:", bg=CARD, fg=TEXT_DIM).pack(side="left", padx=(0,5))
        status_combo = ttk.Combobox(row1, values=[
            "Upcoming", "Scheduled", "Check-in Open", "Boarding", "Gate Closed",
            "Delayed", "Departed", "In Air", "Landed", "Arrived",
            "Completed", "Cancelled"
        ], state="readonly", width=14)
        status_combo.pack(side="left")
        
        def on_select(event):
            if getattr(self, '_updating_ops_grid', False):
                return
            sel = tv.selection()
            if not sel:
                gate_ent.config(validate="none")
                crew_ent.config(validate="none")
                gate_ent.delete(0, tk.END)
                crew_ent.delete(0, tk.END)
                status_combo.set("")
                gate_ent.config(validate="key")
                crew_ent.config(validate="key")
                self._currently_editing_flight_id = None
                return
                
            v = tv.item(sel[0], "values")
            new_selected_fid = v[0]
            
            # Avoid overwriting user edits if they are editing the same flight
            if getattr(self, '_currently_editing_flight_id', None) == new_selected_fid:
                return
                
            self._currently_editing_flight_id = new_selected_fid
            
            gate_ent.config(validate="none")
            crew_ent.config(validate="none")
            
            gate_val = v[6]
            if not gate_val or str(gate_val).upper() in ("NONE", "TBA", "NULL", ""):
                gate_ent_val = ""
            else:
                gate_ent_val = str(gate_val).strip()
                
            crew_val = v[7]
            if not crew_val or str(crew_val).upper() in ("UNASSIGNED", "NONE", "NULL", ""):
                crew_ent_val = ""
            else:
                crew_ent_val = str(crew_val).strip()
                
            gate_ent.delete(0, tk.END)
            gate_ent.insert(0, gate_ent_val)
            
            crew_ent.delete(0, tk.END)
            crew_ent.insert(0, crew_ent_val)
            
            status_val = v[5]
            if not status_val or str(status_val).upper() in ("NONE", "NULL", ""):
                status_val = "Upcoming"
            status_combo.set(status_val)
            
            gate_ent.config(validate="key")
            crew_ent.config(validate="key")
            
        tv.bind("<<TreeviewSelect>>", on_select)

        def update_flight():
            sel = tv.selection()
            if not sel: 
                messagebox.showwarning("Selection Required", "Please select a flight vector from the operational ledger.")
                return
            
            fid = tv.item(sel[0])['values'][0]
            new_gate = gate_ent.get().strip().upper() or "TBA"
            new_crew = crew_ent.get().strip().upper() or "UNASSIGNED"
            new_status = status_combo.get()
            
            if new_gate != "TBA":
                if len(new_gate) != 2 or not new_gate[0].isalpha() or not new_gate[1].isdigit():
                    messagebox.showerror("Validation Error", "Gate must be exactly 1 letter and 1 number (e.g., A5).")
                    return
            
            if new_crew != "UNASSIGNED" and new_crew != "":
                if len(new_crew) != 4:
                    messagebox.showerror("Validation Error", "Crew ID must be exactly 4 characters.")
                    return
                letters = sum(1 for c in new_crew if c.isalpha())
                digits = sum(1 for c in new_crew if c.isdigit())
                if letters != 1 or digits != 3:
                    messagebox.showerror("Validation Error", "Crew ID must contain exactly 1 letter and 3 numbers (e.g., C123).")
                    return
            
            if not new_status:
                messagebox.showwarning("Selection Required", "Please select a valid flight status.")
                return

            conn = get_conn(); c = conn.cursor()
            
            # Fetch old status to check for change
            c.execute("SELECT status FROM flights WHERE id=?", (fid,))
            old_status = c.fetchone()[0]
            
            c.execute("UPDATE flights SET gate=?, crew_id=?, status=? WHERE id=?", (new_gate, new_crew, new_status, fid))
            
            # NOTIFICATION ENGINE TRIGGER
            if new_status != old_status:
                c.execute("SELECT user_id FROM bookings WHERE flight_id=? AND status='Confirmed'", (fid,))
                passengers = c.fetchall()
                
                # Fetch route info for alternative flights search
                c.execute("SELECT source, destination, flight_no FROM flights WHERE id=?", (fid,))
                fi_route = c.fetchone()
                alt_flights_msg = ""
                if fi_route and new_status == "Cancelled":
                    f_src, f_dst, f_no = fi_route
                    c.execute("""
                        SELECT flight_no, departure_date, departure_time 
                        FROM flights 
                        WHERE source=? AND destination=? AND status NOT IN ('Cancelled', 'Completed') AND id != ?
                        LIMIT 3
                    """, (f_src, f_dst, fid))
                    alts = c.fetchall()
                    if alts:
                        alt_flights_msg = "\n\nAvailable alternative flights you can book:\n" + "\n".join(
                            f"• Flight {r_alt[0]} departing {r_alt[1]} at {r_alt[2]}" for r_alt in alts
                        ) + "\n\nPlease visit the search page to book."
                    else:
                        alt_flights_msg = "\n\nCurrently, there are no other active flights scheduled for this route. Please await support or administrative reallocation updates."

                for (uid,) in passengers:
                    if new_status == "Cancelled":
                        msg = f"❌ Flight Cancellation Alert:\n\nWe regret to inform you that Flight {fid} ({tv.item(sel[0])['values'][1]}) has been Cancelled due to operational reasons.{alt_flights_msg}"
                    else:
                        msg = f"Flight {fid} ({tv.item(sel[0])['values'][1]}) status changed to {new_status}. "
                        if new_gate != "TBA": msg += f"Assigned Gate: {new_gate}."
                    c.execute("INSERT INTO notifications(user_id, title, message) VALUES(?,?,?)", 
                              (uid, f"Flight Status Update: {new_status}", msg))
            
            # Check for cancellation reallocation
            has_passengers = False
            if new_status == "Cancelled" and old_status != "Cancelled":
                c.execute("SELECT COUNT(*) FROM bookings WHERE flight_id=? AND status='Confirmed'", (fid,))
                has_passengers = (c.fetchone()[0] > 0)
            
            conn.commit(); conn.close()
            messagebox.showinfo("Success", f"Flight {fid} operational parameters synchronized successfully.")
            self._currently_editing_flight_id = None
            refresh_ops()
            
            if has_passengers:
                if messagebox.askyesno("Flight Cancelled", f"Flight {fid} has active passenger booking(s).\n\nWould you like to reallocate these passengers to another flight now?"):
                    self.show_reallocation_dialog(fid)
 
        tk.Button(cp, text="⚡ APPLY OPERATIONAL SYNC", command=update_flight, bg=ACCENT, fg="white", font=FONT_H2, relief="flat", cursor="hand2", padx=20).pack(side="right")

        def poll_operations_grid():
            if hasattr(self, 'active_tab') and self.active_tab == "operational":
                refresh_ops()
                self.after(3000, poll_operations_grid)
        self.after(3000, poll_operations_grid)

    def show_reallocation_dialog(self, cancelled_fid):
        dialog = tk.Toplevel(self)
        dialog.title("🔄 Passenger Reallocation Desk")
        dialog.geometry("850x750")
        dialog.configure(bg=BG)
        dialog.transient(self) # Keep it on top of master console
        dialog.grab_set()
        
        # Header Badge
        header_frame = tk.Frame(dialog, bg=CARD, pady=15)
        header_frame.pack(fill="x")
        tk.Label(header_frame, text="🔄 PASSENGER REALLOCATION PROTOCOL DESK", font=("Segoe UI", 16, "bold"), fg=TEXT, bg=CARD).pack()
        
        # Cancelled Flight Details
        conn = get_conn(); c = conn.cursor()
        c.execute("SELECT flight_no, airline, source, destination, departure_date, departure_time FROM flights WHERE id=?", (cancelled_fid,))
        f_info = c.fetchone()
        conn.close()
        
        if not f_info:
            dialog.destroy()
            return
            
        fno, airline, src, dst, dep_date, dep_time = f_info
        
        info_panel = tk.Frame(dialog, bg=BG, padx=20, pady=10)
        info_panel.pack(fill="x")
        
        lbl_info = tk.Label(info_panel, text=f"Route: {src} ➔ {dst} | Flight: {fno} ({airline}) | Cancelled Schedule: {dep_date} {dep_time}", font=FONT_BODY, fg=WARNING, bg=BG)
        lbl_info.pack(anchor="w")
        
        # Treeview frame
        frame_passengers = tk.LabelFrame(dialog, text=" Affected Confirmed Passengers ", font=FONT_BODY, bg=CARD, fg=TEXT_DIM, padx=10, pady=10, highlightthickness=1, highlightbackground=BORDER)
        frame_passengers.pack(fill="both", expand=True, padx=20, pady=5)
        
        cols = ("Booking_ID", "PNR", "User_ID", "Passenger Name", "Seat(s)", "Count", "Class")
        tv_pass = make_treeview(frame_passengers, cols, heights=6)
        
        # Styles for the grid
        tv_pass.tag_configure("selected", background=HOVER)
        
        def refresh_passengers():
            tv_pass.delete(*tv_pass.get_children())
            conn = get_conn(); c = conn.cursor()
            c.execute("""
                SELECT b.id, b.pnr, b.user_id, u.name, b.seat_no, b.passenger_count, b.class 
                FROM bookings b 
                JOIN users u ON b.user_id = u.id 
                WHERE b.flight_id=? AND b.status='Confirmed'
            """, (cancelled_fid,))
            for r in c.fetchall():
                tv_pass.insert("", "end", values=r)
            conn.close()
            
        refresh_passengers()

        # Custom Announcement message frame
        msg_frame = tk.Frame(dialog, bg=BG, padx=20, pady=5)
        msg_frame.pack(fill="x")
        tk.Label(msg_frame, text="✉ Custom Announcement / Message to Users:", font=FONT_BODY, fg=TEXT, bg=BG).pack(anchor="w", pady=(5,2))
        
        text_msg = tk.Text(msg_frame, height=3, bg=CARD, fg=TEXT, insertbackground=TEXT, font=FONT_BODY, relief="flat", highlightthickness=1, highlightbackground=BORDER)
        text_msg.pack(fill="x")
        text_msg.insert("1.0", "Flight cancelled due to operational reasons. We apologize for the inconvenience.")
        
        # Alternative Selection Action Zone
        action_frame = tk.Frame(dialog, bg=CARD, padx=20, pady=10, highlightthickness=1, highlightbackground=BORDER)
        action_frame.pack(fill="x", padx=20, pady=(5,15))
        
        tk.Label(action_frame, text="Select Target Alternative Flight:", font=FONT_BODY, fg=TEXT, bg=CARD).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0,2))
        
        # Look up similar flights on same route
        flight_map = {}

        combo_alt = ttk.Combobox(action_frame, font=FONT_BODY, state="readonly", width=55)
        combo_alt.grid(row=1, column=0, columnspan=2, sticky="ew", pady=5)

        lbl_no_alt = tk.Label(action_frame, text="⚠️ NO ACTIVE ALTERNATIVE FLIGHTS FOUND FOR Route!", font=FONT_SMALL, fg=DANGER, bg=CARD)

        def reload_alternatives():
            conn = get_conn(); c = conn.cursor()
            c.execute("""
                SELECT id, flight_no, departure_date, departure_time, available_seats 
                FROM flights 
                WHERE source=? AND destination=? AND status NOT IN ('Cancelled', 'Completed') AND id != ?
            """, (src, dst, cancelled_fid))
            alt_flights = c.fetchall()
            conn.close()
            
            flight_options = []
            flight_map.clear()
            for fid_alt, fno_alt, d_date, d_time, seats_alt in alt_flights:
                opt_str = f"{fid_alt} ({fno_alt}) - Departure: {d_date} {d_time} | Status: Active | Avail Seats: {seats_alt}"
                flight_options.append(opt_str)
                flight_map[opt_str] = (fid_alt, fno_alt, d_date, d_time, seats_alt)
                
            combo_alt.config(values=flight_options)
            if flight_options:
                combo_alt.config(state="readonly")
                combo_alt.current(0)
                lbl_no_alt.grid_remove()
            else:
                combo_alt.config(state="disabled")
                combo_alt.set("")
                lbl_no_alt.grid(row=2, column=0, sticky="w")

        reload_alternatives()

        def trigger_emergency_builder():
            # Get original flight details to pre-populate
            conn = get_conn(); c = conn.cursor()
            c.execute("SELECT base_price, total_seats, airline FROM flights WHERE id=?", (cancelled_fid,))
            orig_res = c.fetchone()
            conn.close()
            
            orig_price = orig_res[0] if orig_res else 4500.0
            orig_cap = orig_res[1] if orig_res else 180
            orig_airline = orig_res[2] if orig_res else "Skyline Air"
            
            self.show_emergency_flight_builder(
                dialog, src, dst, dep_date, dep_time, orig_price, orig_cap, orig_airline,
                on_success=reload_alternatives, cancelled_fid=cancelled_fid
            )

        btn_new_ef = tk.Button(action_frame, text="➕ Create Emergency Flight", command=trigger_emergency_builder, bg=ACCENT2, fg="white", font=FONT_SMALL, relief="flat", cursor="hand2", padx=10, pady=4)
        btn_new_ef.grid(row=2, column=1, sticky="e", pady=5)
            
        def do_reallocate():
            sel = tv_pass.selection()
            if not sel:
                # Ask to reallocate all
                if not tv_pass.get_children():
                    messagebox.showinfo("Status", "All passengers have already been processed.")
                    return
                if not messagebox.askyesno("Confirm Bulk Reallocation", "No specific passenger selected. Do you want to reallocate ALL active bookings for this flight?"):
                    return
                sel = tv_pass.get_children()
                
            chosen_opt = combo_alt.get()
            if not chosen_opt:
                messagebox.showerror("Conflict", "Please select a valid target alternative flight vector.")
                return
                
            alt_fid, alt_fno, alt_dep_date, alt_dep_time, alt_avail_seats = flight_map[chosen_opt]
            custom_announcement = text_msg.get("1.0", "end-1c").strip()
            
            # Fetch booking detail lists
            conn = get_conn(); c = conn.cursor()
            total_passengers = 0
            bookings_list = []
            
            for item in sel:
                vals = tv_pass.item(item, "values")
                b_id, pnr, u_id, name, seats, pass_cnt, cls = vals
                total_passengers += int(pass_cnt)
                bookings_list.append((b_id, pnr, u_id, name, pass_cnt, seats))
                
            # Perform seat availability checks
            if alt_avail_seats < total_passengers:
                if not messagebox.askyesno("Capacity Notification", f"Attention: Destination flight has {alt_avail_seats} seats but you are moving {total_passengers} passengers.\nAre you sure you want to overbook?"):
                    conn.close()
                    return
                    
            # Transaction block
            try:
                for b_id, pnr, u_id, name, pass_cnt, seats in bookings_list:
                    # Update booking flight_id
                    c.execute("UPDATE bookings SET flight_id = ? WHERE id = ?", (alt_fid, b_id))
                    
                    # Generate user notification message
                    notif_msg = f"🔔 Important Flight Reallocation:\n\nAnnouncement from Admin: {custom_announcement}\n\nYour booked flight {cancelled_fid} has been cancelled. You have been reallocated to Flight {alt_fid} ({alt_fno}) from {src} to {dst}. Departure date: {alt_dep_date} {alt_dep_time}. Your seat remains {seats}."
                    c.execute("INSERT INTO notifications (user_id, title, message) VALUES (?, ?, ?)", 
                              (u_id, "Flight Reallocation Notice", notif_msg))
                              
                # Adjust seat capacities
                c.execute("UPDATE flights SET available_seats = available_seats + ? WHERE id = ?", (total_passengers, cancelled_fid))
                c.execute("UPDATE flights SET available_seats = MAX(0, available_seats - ?) WHERE id = ?", (total_passengers, alt_fid))
                
                conn.commit()
                messagebox.showinfo("Reallocation Finished", f"Successfully reallocated {total_passengers} passenger(s) onto flight vector {alt_fid}.")
                dialog.destroy()
                self.load_operational_manager() # reload table stats
            except Exception as ex:
                conn.rollback()
                messagebox.showerror("Error", f"Failed to execute reallocation: {str(ex)}")
            finally:
                conn.close()

        def do_cancel_refund():
            sel = tv_pass.selection()
            if not sel:
                if not tv_pass.get_children():
                    messagebox.showinfo("Status", "All passengers have already been processed.")
                    return
                if not messagebox.askyesno("Confirm Bulk Cancellation", "No specific passenger selected. Cancel and refund ALL remaining passengers' bookings?"):
                    return
                sel = tv_pass.get_children()
                
            custom_announcement = text_msg.get("1.0", "end-1c").strip()
            
            conn = get_conn(); c = conn.cursor()
            total_passengers = 0
            bookings_list = []
            
            for item in sel:
                vals = tv_pass.item(item, "values")
                b_id, pnr, u_id, name, seats, pass_cnt, cls = vals
                c.execute("SELECT amount FROM bookings WHERE id=?", (b_id,))
                amount = c.fetchone()[0]
                total_passengers += int(pass_cnt)
                bookings_list.append((b_id, pnr, u_id, name, pass_cnt, amount))
                
            try:
                for b_id, pnr, u_id, name, pass_cnt, amount in bookings_list:
                    # Update status to Cancelled and set full refund
                    c.execute("""
                        UPDATE bookings 
                        SET status = 'Cancelled', cancellation_date = datetime('now'), refund_amount = ? 
                        WHERE id = ?
                    """, (amount, b_id))
                    
                    # Notify passenger about cancellation
                    notif_msg = f"❌ Flight Cancellation Notice:\n\nAnnouncement from Admin: {custom_announcement}\n\nYour booked flight {cancelled_fid} has been cancelled by the airline. A full refund of INR {amount:,.2f} has been processed back to your original payment method."
                    c.execute("INSERT INTO notifications (user_id, title, message) VALUES (?, ?, ?)", 
                              (u_id, "Flight Cancellation & Refund", notif_msg))
                    
                # Adjust seat capacity for cancelled flight (restore seats)
                c.execute("UPDATE flights SET available_seats = available_seats + ? WHERE id = ?", (total_passengers, cancelled_fid))
                
                conn.commit()
                messagebox.showinfo("Success", f"Successfully cancelled and refunded {total_passengers} passenger booking(s).")
                dialog.destroy()
                self.load_operational_manager()
            except Exception as ex:
                conn.rollback()
                messagebox.showerror("Error", f"Failed to execute cancellation: {str(ex)}")
            finally:
                conn.close()

        action_frame.columnconfigure(0, weight=1)
        action_frame.columnconfigure(1, weight=1)
        
        btn_realloc = tk.Button(action_frame, text="🔄 REALLOCATE PASSSENGERS", command=do_reallocate, bg=SUCCESS, fg="white", font=("Segoe UI", 11, "bold"), relief="flat", cursor="hand2", pady=10)
        btn_realloc.grid(row=3, column=0, sticky="ew", padx=(0,5), pady=(10,0))
        
        btn_refund = tk.Button(action_frame, text="❌ CANCEL & REFUND PASSENGERS", command=do_cancel_refund, bg=DANGER, fg="white", font=("Segoe UI", 11, "bold"), relief="flat", cursor="hand2", pady=10)
        btn_refund.grid(row=3, column=1, sticky="ew", padx=(5,0), pady=(10,0))

    def load_airport_manager(self):
        self.highlight_tab("airports")
        self.clear_workspace()
        tk.Label(self.workspace, text="🏢 Airport Infrastructure Hub Management", fg=TEXT, bg=BG, font=FONT_TITLE).pack(anchor="w", pady=(0,10))

        # 1. CORE OPERATIONAL LOGIC (Must be defined before UI binding)
        def refresh(query=""):
            for item in tv.get_children(): tv.delete(item)
            conn = get_conn()
            c = conn.cursor()
            q = "SELECT * FROM airports"
            if query:
                q += f" WHERE name LIKE '%{query}%' OR city LIKE '%{query}%' OR country LIKE '%{query}%'"
            c.execute(q)
            for r in c.fetchall(): tv.insert("", "end", values=r)
            conn.close()

        def add_airport():
            aid, name, city, country = e_id.get().strip().upper(), e_name.get().strip(), e_city.get().strip(), e_country.get().strip()
            if not (aid and name and city and country):
                messagebox.showerror("Error", "All fields required.")
                return

            # Advanced Structural & Semantic Integrity Validation
            is_valid_name_city, matched_entry = validate_airport_name_and_city(name, city)
            if not matched_entry:
                messagebox.showerror("Invalid Airport Name", "Airport Name does not exist in the official dataset.")
                return

            if not is_valid_name_city:
                messagebox.showerror("Invalid City", f"For airport '{name}', city served must be exactly '{matched_entry['city']}'.")
                return

            state = matched_entry["state"]
            if not validate_airport_id(aid, state):
                expected_prefix = state[:3].upper()
                messagebox.showerror("Invalid ID", f"Airport ID must start with '{expected_prefix}' (the first 3 characters of state '{state}' in uppercase) followed by exactly 3 numbers (except 000).")
                return
            
            conn = get_conn()
            c = conn.cursor()
            try:
                c.execute("INSERT INTO airports(id, name, city, country) VALUES(?,?,?,?)", (aid, name, city, country))
                conn.commit()
                # Excel sync
                if Workbook:
                    try:
                        wb = openpyxl.load_workbook(EXCEL_PATH)
                        if "Airports" not in wb.sheetnames:
                            ws = wb.create_sheet("Airports")
                            ws.append(["ID", "Name", "City", "Country"])
                        else:
                            ws = wb["Airports"]
                        ws.append([aid, name, city, country])
                        wb.save(EXCEL_PATH)
                    except: pass
                
                messagebox.showinfo("Success", "Airport added and synced to Excel.")
                refresh()
                # Clear fields
                e_id.delete(0, 'end'); e_name.delete(0, 'end'); e_city.delete(0, 'end'); e_country.delete(0, 'end')
            except sqlite3.IntegrityError:
                messagebox.showerror("Error", "ID already exists.")
            except sqlite3.DatabaseError as de:
                messagebox.showerror("Database Error", f"Failed to execute addition: {str(de)}")
            finally:
                conn.close()

        # 2. VALIDATION CMD DEFINITIONS
        def v_aid(P):
            if len(P) > 6: return False
            for i, c in enumerate(P):
                if i < 3:
                    if not c.isalpha(): return False
                else:
                    if not c.isdigit(): return False
            return True
        v_aid_cmd = (self.register(v_aid), "%P")

        def v_alpha_name(P):
            if len(P) > 80: return False
            return all(c.isalpha() or c.isspace() for c in P)
        v_name_cmd = (self.register(v_alpha_name), "%P")

        def v_city_country(P):
            if len(P) > 30: return False
            return all(c.isalpha() or c.isspace() for c in P)
        v_loc_cmd = (self.register(v_city_country), "%P")

        # 3. UI LAYOUT CONSOLE
        form = tk.Frame(self.workspace, bg=CARD, padx=20, pady=20, highlightthickness=1, highlightbackground=BORDER)
        form.pack(fill="x", pady=10)

        r1 = tk.Frame(form, bg=CARD)
        r1.pack(fill="x", pady=5)

        tk.Label(r1, text="Airport ID (3 Letters + 3 Numbers)", bg=CARD, fg=TEXT_DIM, font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w")
        e_id = tk.Entry(r1, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, validate="key", validatecommand=v_aid_cmd)
        e_id.grid(row=1, column=0, sticky="ew", padx=5, ipady=5)

        tk.Label(r1, text="Airport Name (Alpha Max 80)", bg=CARD, fg=TEXT_DIM, font=("Segoe UI", 9)).grid(row=0, column=1, sticky="w")
        e_name = tk.Entry(r1, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, validate="key", validatecommand=v_name_cmd)
        e_name.grid(row=1, column=1, sticky="ew", padx=5, ipady=5)

        r2 = tk.Frame(form, bg=CARD)
        r2.pack(fill="x", pady=5)

        tk.Label(r2, text="City (Letters Only Max 30)", bg=CARD, fg=TEXT_DIM, font=("Segoe UI", 9)).grid(row=0, column=0, sticky="w")
        e_city = tk.Entry(r2, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, validate="key", validatecommand=v_loc_cmd)
        e_city.grid(row=1, column=0, sticky="ew", padx=5, ipady=5)

        tk.Label(r2, text="Country (Letters Only Max 30)", bg=CARD, fg=TEXT_DIM, font=("Segoe UI", 9)).grid(row=0, column=1, sticky="w")
        e_country = tk.Entry(r2, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, validate="key", validatecommand=v_loc_cmd)
        e_country.grid(row=1, column=1, sticky="ew", padx=5, ipady=5)

        r1.columnconfigure(0, weight=1); r1.columnconfigure(1, weight=1)
        r2.columnconfigure(0, weight=1); r2.columnconfigure(1, weight=1)

        tk.Button(form, text="➕ CONFIRM & ADD AIRPORT TO DATASET", command=add_airport, bg=SUCCESS, fg="white", font=FONT_H2, relief="flat", cursor="hand2", pady=10).pack(fill="x", pady=(10,0))

        # 4. DASHBOARD & LEDGER VIEW
        filter_bar = tk.Frame(self.workspace, bg=CARD, padx=10, pady=8, highlightthickness=1, highlightbackground=BORDER)
        filter_bar.pack(fill="x", pady=5)
        tk.Label(filter_bar, text="🔍 Live Filter Airports:", fg=TEXT_DIM, bg=CARD, font=FONT_SMALL).pack(side="left", padx=5)
        search_var = tk.StringVar()
        search_ent = tk.Entry(filter_bar, textvariable=search_var, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", width=40)
        search_ent.pack(side="left", padx=5, ipady=2)

        cols = ("ID", "Name", "City", "Country")
        tv = make_treeview(self.workspace, cols, heights=12)

        search_var.trace_add("write", lambda *_: refresh(search_var.get().strip()))
        refresh()


    def load_flight_manager(self):
        self.highlight_tab("flights")
        self.clear_workspace()
        tk.Label(self.workspace, text="✈ Dynamic Flight Logistics Architecture Dispatch Manager Engine", fg=TEXT, bg=BG, font=FONT_TITLE).pack(anchor="w", pady=(0,10))
        
        # 0. DEFINITIONS
        columns = ("Flight_ID", "Flight_No", "Airline", "Source", "Destination", "Departure_Date", "Departure_Time", "Arrival_Date", "Arrival_Time", "Duration", "Available_Seats", "Base_Price", "Aircraft", "Status")

        # 1. CORE OPERATIONAL LOGIC & SYNC
        def sync_ledger_table():
            # Clear existing items
            for item in tv.get_children(): 
                tv.delete(item)
            
            conn = get_conn()
            c = conn.cursor()
            
            # 1. First, always try to fetch and show the very last row added (highest rowid)
            # 2. Then show the rest of the 50 recent flights
            c.execute("""
                SELECT id, flight_no, airline, source, destination, departure_date, departure_time, 
                       arrival_date, arrival_time, duration, available_seats, base_price, aircraft, status 
                FROM flights ORDER BY rowid DESC LIMIT 50
            """)
            rows = c.fetchall()
            conn.close()

            for i, r in enumerate(rows):
                # Tag the newly added flight for visual confirmation (Electric Blue highlight)
                tag = ("NewFlight",) if getattr(self, '_just_added_fid', None) == r[0] else ()
                tv.insert("", "end", values=r, tags=tag)
            
            # Force focus to the top of the list if there are items
            if tv.get_children():
                top_item = tv.get_children()[0]
                tv.see(top_item)
                tv.selection_set(top_item)

        def commit_dispatch_engine():
            fid = ent_id.get().strip().upper()
            fno = ent_no.get().strip().upper()
            air = ent_air.get().strip()
            src = ent_src.get().strip()
            dst = ent_dst.get().strip()
            d_d = ent_dd.get().strip()
            d_t = ent_dt.get().strip()
            a_d = ent_ad.get().strip()
            a_t = ent_at.get().strip()
            cap = ent_cap.get().strip()
            prc = ent_prc.get().strip()
            ac_m = ent_ac.get().strip().upper()
            stat = "Scheduled"

            if not (fid and fno and air and src and dst and d_d and d_t and a_d and a_t and cap and prc and ac_m):
                messagebox.showerror("Error", "All fields required for flight deployment.")
                return

            valid_airlines = ["IndiGo", "Air India", "Akasa Air", "SpiceJet", "Vistara", "AirAsia India"]
            if air not in valid_airlines:
                messagebox.showerror("Invalid Airline", f"Invalid Airline Operator. Please enter a valid airline name: {', '.join(valid_airlines)}")
                return

            if not validate_city_for_dispatch(src):
                messagebox.showerror("Invalid Location", "Source Hub must be a valid operational city served by an airport from our dataset.")
                return

            if not validate_city_for_dispatch(dst):
                messagebox.showerror("Invalid Location", "Destination Hub must be a valid operational city served by an airport from our dataset.")
                return

            # Normalize values to Title Case before storage
            src = src.strip().title()
            dst = dst.strip().title()

            if src == dst:
                messagebox.showerror("Invalid Location", "Source and Destination Hubs cannot be the same.")
                return

            if not (len(cap) == 2 and cap.isdigit()):
                messagebox.showerror("Error", "Total Capacity must be exactly a 2-digit number.")
                return

            if not (1 <= int(cap) <= 70):
                messagebox.showerror("Error", "Total Capacity must be within 70 (1-70).")
                return

            if not (re.match(r"^[A-Z]{2}\d{5}$", fid) and re.match(r"^[A-Z]{2}\d{3}$", fno)):
                messagebox.showerror("Error", "ID/No constraints not met (ID: 2Alpha+5Num, No: 2Alpha+3Num).")
                return

            def to_24h(t_str, ampm):
                try:
                    h, m = map(int, t_str.split(":"))
                    if ampm == "PM" and h != 12: h += 12
                    if ampm == "AM" and h == 12: h = 0
                    return f"{h:02d}:{m:02d}"
                except: return t_str

            dt_24 = to_24h(d_t, v_dt_ampm.get())
            at_24 = to_24h(a_t, v_at_ampm.get())

            try:
                dt_dep = datetime.strptime(f"{d_d} {dt_24}", "%d/%m/%Y %H:%M")
                dt_arr = datetime.strptime(f"{a_d} {at_24}", "%d/%m/%Y %H:%M")
                if not re.match(r"^[A-Z]{2}\d{3}$", ac_m):
                    messagebox.showerror("Constraint Error", "Aircraft model must be exactly 5 characters: 2 Alpha + 3 Numbers (e.g., AS843).")
                    return
                if dt_dep >= dt_arr:
                    messagebox.showerror("Constraint Error", "Departure must be before Arrival.")
                    return
                diff = dt_arr - dt_dep
                dh, dm = (diff.seconds // 3600 + diff.days * 24), (diff.seconds % 3600) // 60
                dur_str = f"{dh}h {dm}m"
            except:
                messagebox.showerror("Format Error", "Invalid Date/Time configuration.")
                return

            conn = get_conn()
            c = conn.cursor()
            try:
                c.execute("""
                    INSERT INTO flights(id, flight_no, airline, source, destination, departure_date, departure_time, arrival_date, arrival_time, duration, available_seats, total_seats, base_price, aircraft, status)
                    VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                """, (fid, fno, air, src, dst, d_d, dt_24, a_d, at_24, dur_str, int(cap), int(cap), float(prc), ac_m, stat))
                conn.commit()
                if Workbook:
                    try:
                        wb = openpyxl.load_workbook(EXCEL_PATH)
                        wb.active.append([fid, fno, air, src, dst, d_d, dt_24, a_d, at_24, float(prc), int(cap), ac_m])
                        wb.save(EXCEL_PATH)
                    except: pass
                messagebox.showinfo("Success", "Flight node confirmed and added to operational dataset.")
                self._just_added_fid = fid
                # Clear fields
                ent_id.delete(0, 'end'); ent_no.delete(0, 'end')
                ent_cap.delete(0, 'end'); ent_prc.delete(0, 'end'); ent_ac.delete(0, 'end')
                
                self.update_idletasks()
                sync_ledger_table()
            except sqlite3.IntegrityError:
                messagebox.showerror("Identity Conflict", "System node ID already registered.")
            except Exception as e:
                messagebox.showerror("Deployment Error", f"Failed to sync dataset: {str(e)}")
            finally: 
                conn.close()
                # Run sync again after closing connection to ensure ledger visibility
                self.after(100, sync_ledger_table)

        # 2. VALIDATION CMD SETUP
        def v_fid(P):
            if len(P) > 7: return False
            for i, c in enumerate(P):
                if i < 2:
                    if not c.isalpha(): return False
                else:
                    if not c.isdigit(): return False
            return True
        def v_fno(P):
            if len(P) > 5: return False
            for i, c in enumerate(P):
                if i < 2:
                    if not c.isalpha(): return False
                else:
                    if not c.isdigit(): return False
            return True
        def v_alpha(P, limit):
            if len(P) > int(limit): return False
            return all(c.isalpha() or c.isspace() for c in P)
        def v_num(P, limit):
            if len(P) > int(limit): return False
            return P.isdigit() or P == ""

        def v_ac_model(P):
            if len(P) > 5: return False
            for i, c in enumerate(P):
                if i < 2:
                    if not (c.isalpha() or c == ""): return False
                else:
                    if not (c.isdigit() or c == ""): return False
            return True
        
        cmd_fid = (self.register(v_fid), "%P")
        cmd_fno = (self.register(v_fno), "%P")
        cmd_air = (self.register(lambda P: v_alpha(P, 15)), "%P")
        cmd_hub = (self.register(lambda P: v_alpha(P, 20)), "%P")
        cmd_cap = (self.register(lambda P: v_num(P, 2)), "%P")
        cmd_prc = (self.register(lambda P: v_num(P, 7)), "%P")
        cmd_mod = (self.register(v_ac_model), "%P")

        # 3. UI FORM PANEL (TOP)
        form_panel = tk.Frame(self.workspace, bg=CARD, padx=14, pady=14, highlightthickness=1, highlightbackground=BORDER)
        form_panel.pack(fill="x", pady=5)

        r1 = tk.Frame(form_panel, bg=CARD)
        r1.pack(fill="x", pady=4)
        tk.Label(r1, text="Flight ID (2 Alpha + 5 Num)", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).grid(row=0, column=0, sticky="w", padx=6)
        ent_id = tk.Entry(r1, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", validate="key", validatecommand=cmd_fid)
        ent_id.grid(row=1, column=0, sticky="ew", padx=6, ipady=4)
        tk.Label(r1, text="Flight Number (2 Alpha + 3 Num)", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).grid(row=0, column=1, sticky="w", padx=6)
        ent_no = tk.Entry(r1, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", validate="key", validatecommand=cmd_fno)
        ent_no.grid(row=1, column=1, sticky="ew", padx=6, ipady=4)
        tk.Label(r1, text="Airline Operator (Letters Only, Max 15)", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).grid(row=0, column=2, sticky="w", padx=6)
        ent_air = tk.Entry(r1, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", validate="key", validatecommand=cmd_air)
        ent_air.grid(row=1, column=2, sticky="ew", padx=6, ipady=4)

        r2 = tk.Frame(form_panel, bg=CARD)
        r2.pack(fill="x", pady=4)
        tk.Label(r2, text="Source Hub (Letters Only, Max 20)", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).grid(row=0, column=0, sticky="w", padx=6)
        ent_src = tk.Entry(r2, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", validate="key", validatecommand=cmd_hub)
        ent_src.grid(row=1, column=0, sticky="ew", padx=6, ipady=4)
        tk.Label(r2, text="Destination Hub (Letters Only, Max 20)", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).grid(row=0, column=1, sticky="w", padx=6)
        ent_dst = tk.Entry(r2, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", validate="key", validatecommand=cmd_hub)
        ent_dst.grid(row=1, column=1, sticky="ew", padx=6, ipady=4)
        tk.Label(r2, text="Departure Date (DD/MM/YYYY)", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).grid(row=0, column=2, sticky="w", padx=6)
        ent_dd = tk.Entry(r2, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat")
        ent_dd.insert(0, datetime.now().strftime("%d/%m/%Y")); ent_dd.grid(row=1, column=2, sticky="ew", padx=6, ipady=4)

        r3 = tk.Frame(form_panel, bg=CARD)
        r3.pack(fill="x", pady=4)
        t_box1 = tk.Frame(r3, bg=CARD); t_box1.grid(row=0, column=0, sticky="w", padx=6)
        tk.Label(t_box1, text="Departure Time (HH:MM)", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).pack(side="left")
        t_row1 = tk.Frame(r3, bg=CARD); t_row1.grid(row=1, column=0, sticky="ew", padx=6)
        ent_dt = tk.Entry(t_row1, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", width=10); ent_dt.pack(side="left", fill="x", expand=True, ipady=4)
        v_dt_ampm = tk.StringVar(value="AM"); ttk.Combobox(t_row1, textvariable=v_dt_ampm, values=["AM", "PM"], state="readonly", width=4).pack(side="left", padx=(4,0), ipady=3)
        tk.Label(r3, text="Arrival Date (DD/MM/YYYY)", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).grid(row=0, column=1, sticky="w", padx=6)
        ent_ad = tk.Entry(r3, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat"); ent_ad.insert(0, datetime.now().strftime("%d/%m/%Y")); ent_ad.grid(row=1, column=1, sticky="ew", padx=6, ipady=4)
        t_box2 = tk.Frame(r3, bg=CARD); t_box2.grid(row=0, column=2, sticky="w", padx=6)
        tk.Label(t_box2, text="Arrival Time (HH:MM)", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).pack(side="left")
        t_row2 = tk.Frame(r3, bg=CARD); t_row2.grid(row=1, column=2, sticky="ew", padx=6)
        ent_at = tk.Entry(t_row2, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", width=10); ent_at.pack(side="left", fill="x", expand=True, ipady=4)
        v_at_ampm = tk.StringVar(value="AM"); ttk.Combobox(t_row2, textvariable=v_at_ampm, values=["AM", "PM"], state="readonly", width=4).pack(side="left", padx=(4,0), ipady=3)

        r4 = tk.Frame(form_panel, bg=CARD)
        r4.pack(fill="x", pady=4)
        tk.Label(r4, text="Total Capacity (2 Digits, max 70)", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).grid(row=0, column=0, sticky="w", padx=6)
        ent_cap = tk.Entry(r4, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", validate="key", validatecommand=cmd_cap); ent_cap.grid(row=1, column=0, sticky="ew", padx=6, ipady=4)
        tk.Label(r4, text="Base Price (Numeric, Max 7)", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).grid(row=0, column=1, sticky="w", padx=6)
        ent_prc = tk.Entry(r4, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", validate="key", validatecommand=cmd_prc); ent_prc.grid(row=1, column=1, sticky="ew", padx=6, ipady=4)
        tk.Label(r4, text="Aircraft (2 Alpha + 3 Num)", bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).grid(row=0, column=2, sticky="w", padx=6)
        ent_ac = tk.Entry(r4, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat", validate="key", validatecommand=cmd_mod, width=10); ent_ac.grid(row=1, column=2, sticky="ew", padx=6, ipady=4)

        for ri in [r1, r2, r3, r4]: ri.columnconfigure(0, weight=1); ri.columnconfigure(1, weight=1); ri.columnconfigure(2, weight=1)

        tk.Button(form_panel, text="➕ CONFIRM & ADD FLIGHT TO DATASET (SYNC EXCEL)", command=commit_dispatch_engine, bg=SUCCESS, fg="white", font=("Segoe UI", 11, "bold"), relief="flat", cursor="hand2", pady=10).pack(fill="x", pady=(10,0))

        # 4. UNIFIED DASHBOARD LEDGER (BOTTOM)
        tk.Label(self.workspace, text="─── Comprehensive Unified Flight Ledger & Analytics Dataset ───", bg=BG, fg=TEXT_DIM, font=("Segoe UI", 11, "bold")).pack(pady=(15,5))
        tv = make_treeview(self.workspace, columns, heights=14)
        tv.tag_configure("NewFlight", background="#1E3A8A", foreground=SUCCESS)
        
        sync_ledger_table()

    def load_user_registry(self):
        self.highlight_tab("users")
        self.clear_workspace()
        tk.Label(self.workspace, text="👥 Registered Client Database Structural Ledgers Console Matrix Tracking", fg=TEXT, bg=BG, font=FONT_TITLE).pack(anchor="w", pady=(0,10))

        search_bar = tk.Frame(self.workspace, bg=CARD, padx=10, pady=10, highlightthickness=1, highlightbackground=BORDER)
        search_bar.pack(fill="x", pady=5)

        # Specific Administrative Search Constraint for this Ledger (Email Focused)
        def v_search_strict(P):
            if len(P) > 25: return False
            for i, char in enumerate(P):
                if i < 3:
                    if not char.isalpha(): return False
            return True

        vcmd_em = (self.register(v_search_strict), "%P")
        tk.Label(search_bar, text="Filter Records (3 Letters Start, Max 25):", fg=TEXT_DIM, bg=CARD, font=FONT_SMALL).pack(side="left", padx=6)
        search_var = tk.StringVar()
        search_ent = tk.Entry(search_bar, textvariable=search_var, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, width=40, relief="flat", highlightthickness=1, validate="key", validatecommand=vcmd_em)
        search_ent.pack(side="left", padx=10, ipady=3)

        def view_selected_history():
            sel = tv.selection()
            if not sel:
                # If filtered to one, auto-select it
                items = tv.get_children()
                if len(items) == 1:
                    u_id = tv.item(items[0], "values")[0]
                    u_name = tv.item(items[0], "values")[1]
                    self.load_client_history(u_id, u_name)
                    return
                messagebox.showwarning("Selection Required", "Please select a client from the matrix to view their operational history.")
                return
            
            u_id = tv.item(sel[0], "values")[0]
            u_name = tv.item(sel[0], "values")[1]
            self.load_client_history(u_id, u_name)

        tk.Button(search_bar, text="🔍 OPEN FULL HISTORY MATRIX", command=view_selected_history, bg=ACCENT, fg="white", font=("Segoe UI", 10, "bold"), relief="flat", cursor="hand2", padx=20).pack(side="left", padx=10)

        # EXACTLY SYNCED COLUMNS MAPPING TO DATABASE TABLES
        columns = ("User_ID", "Full_Profile_Name", "Email_Address", "Contact_Phone_Node", "Total_Reservations", "Total_Cancelled")
        tv = make_treeview(self.workspace, columns, heights=16)

        def refresh_table(query_term=""):
            for item in tv.get_children(): tv.delete(item)
            conn = get_conn()
            c = conn.cursor()
            q = """
                SELECT u.id, u.name, u.email, u.phone,
                       (SELECT COUNT(*) FROM bookings WHERE user_id=u.id),
                       (SELECT COUNT(*) FROM bookings WHERE user_id=u.id AND status='Cancelled')
                FROM users u WHERE u.role='user'
            """
            if query_term and len(query_term) >= 2:
                q += f" AND (u.name LIKE '%{query_term}%' OR u.email LIKE '%{query_term}%')"
            
            c.execute(q)
            for r in c.fetchall(): tv.insert("", "end", values=r)
            conn.close()

        search_var.trace_add("write", lambda *_: refresh_table(search_var.get().strip()))
        refresh_table()


    def load_client_history(self, user_id, user_name):
        """Generates a deep-dive operational history view for a specific client identity."""
        self.highlight_tab("users")
        self.clear_workspace()
        
        header = tk.Frame(self.workspace, bg=BG)
        header.pack(fill="x", pady=(0, 20))
        
        tk.Button(header, text="⬅ Back to Registry", command=self.load_user_registry, bg=BORDER, fg=TEXT, font=FONT_SMALL, relief="flat", padx=10).pack(side="left")
        tk.Label(header, text=f"📋 Operational History Matrix: {user_name} (ID: {user_id})", fg=TEXT, bg=BG, font=FONT_H1).pack(side="left", padx=20)

        # Summary Metrics for this User
        conn = get_conn()
        c = conn.cursor()
        c.execute("SELECT COUNT(*), TOTAL(amount) FROM bookings WHERE user_id=? AND status='Confirmed'", (user_id,))
        confirmed_stats = c.fetchone()
        c.execute("SELECT COUNT(*) FROM bookings WHERE user_id=? AND status='Cancelled'", (user_id,))
        cancelled_count = c.fetchone()[0]

        metrics_bar = tk.Frame(self.workspace, bg=CARD, highlightthickness=1, highlightbackground=BORDER, padx=10, pady=10)
        metrics_bar.pack(fill="x", pady=10)
        
        m_data = [
            ("TOTAL CONFIRMED", str(confirmed_stats[0]), SUCCESS),
            ("LIFETIME EXPENDITURE", f"₹{confirmed_stats[1]:,.2f}", WARNING),
            ("CANCELLED ORDERS", str(cancelled_count), DANGER)
        ]
        for t, v, col in m_data:
            f = tk.Frame(metrics_bar, bg=CARD)
            f.pack(side="left", expand=True)
            tk.Label(f, text=t, font=FONT_SMALL, fg=TEXT_DIM, bg=CARD).pack()
            tk.Label(f, text=v, font=("Segoe UI", 16, "bold"), fg=col, bg=CARD).pack()

        # Detailed Booking Ledger
        columns = ("PNR", "Flight", "Seats", "Class", "Amount", "Status", "Booked_At")
        tv = make_treeview(self.workspace, columns, heights=15)
        
        c.execute("""
            SELECT b.pnr, b.flight_id, b.passenger_count, b.class, b.amount, b.status, b.booked_at 
            FROM bookings b WHERE b.user_id=? ORDER BY b.booked_at DESC
        """, (user_id,))
        
        for r in c.fetchall():
            tag = ()
            if r[5] == 'Cancelled': tag = ("Cancelled",)
            tv.insert("", "end", values=r, tags=tag)
            
        tv.tag_configure("Cancelled", foreground=TEXT_DIM)
        conn.close()

    def load_bookings_directory(self):
        self.highlight_tab("bookings")
        self.clear_workspace()
        tk.Label(self.workspace, text="🎟 Booked Flights Directory", fg=TEXT, bg=BG, font=FONT_TITLE).pack(anchor="w", pady=(0,10))

        # Search / Filter Bar
        search_bar = tk.Frame(self.workspace, bg=CARD, padx=10, pady=10, highlightthickness=1, highlightbackground=BORDER)
        search_bar.pack(fill="x", pady=5)

        tk.Label(search_bar, text="🔍 Filter Bookings:", fg=TEXT_DIM, bg=CARD, font=FONT_SMALL).pack(side="left", padx=6)
        search_var = tk.StringVar()
        search_ent = tk.Entry(search_bar, textvariable=search_var, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, width=40, relief="flat", highlightthickness=1)
        search_ent.pack(side="left", padx=10, ipady=3)

        # Booking Ledger Grid
        columns = ("PNR", "Flight_ID", "Flight_No", "Passenger_Name", "Email", "Seat_No", "Class", "Amount", "Status", "Booked_At")
        tv = make_treeview(self.workspace, columns, heights=16)

        custom_widths = {
            "PNR": 100,
            "Flight_ID": 90,
            "Flight_No": 100,
            "Passenger_Name": 160,
            "Email": 180,
            "Seat_No": 80,
            "Class": 90,
            "Amount": 100,
            "Status": 110,
            "Booked_At": 150
        }
        for col, w in custom_widths.items():
            tv.column(col, width=w)

        # Style tag for Cancelled rows
        tv.tag_configure("Cancelled", foreground=TEXT_DIM)

        def refresh_table(query_term=""):
            for item in tv.get_children():
                tv.delete(item)
            conn = get_conn()
            c = conn.cursor()
            q = """
                SELECT b.pnr, b.flight_id, f.flight_no, u.name, u.email, b.seat_no, b.class, b.amount, b.status, b.booked_at
                FROM bookings b
                JOIN flights f ON b.flight_id = f.id
                JOIN users u ON b.user_id = u.id
            """
            params = []
            if query_term:
                q += """ WHERE b.pnr LIKE ? OR b.flight_id LIKE ? OR f.flight_no LIKE ? OR u.name LIKE ? OR u.email LIKE ?"""
                like_term = f"%{query_term}%"
                params = [like_term]*5
                
            q += " ORDER BY b.booked_at DESC"
            c.execute(q, params)
            for r in c.fetchall():
                tag = ("Cancelled",) if r[8] == 'Cancelled' else ()
                tv.insert("", "end", values=(
                    r[0], r[1], r[2], r[3], r[4], r[5], r[6], f"₹{r[7]:,.2f}", r[8], r[9]
                ), tags=tag)
            conn.close()

        search_var.trace_add("write", lambda *_: refresh_table(search_var.get().strip()))
        refresh_table()

        # Emergency Cancellation Control Desk Panel
        cp = tk.Frame(self.workspace, bg=CARD, padx=20, pady=15, highlightthickness=1, highlightbackground=BORDER)
        cp.pack(fill="x", pady=15)

        def do_emergency_cancel():
            sel = tv.selection()
            if not sel:
                messagebox.showwarning("Selection Required", "Please select a booked flight reservation to cancel.")
                return
            
            vals = tv.item(sel[0], "values")
            pnr_val, fid, fno, name, email, seat, cls, amount_str, status, booked_at = vals
            
            if status == "Cancelled":
                messagebox.showwarning("Already Voided", "This flight booking is already cancelled.")
                return
                
            clean_amt_str = amount_str.replace("₹", "").replace(",", "")
            try:
                amt = float(clean_amt_str)
            except ValueError:
                amt = 0.0

            if messagebox.askyesno("Confirm Emergency Cancellation", 
                                   f"Are you sure you want to cancel booking PNR: {pnr_val} for {name} ({email}) due to an emergency?\n\nThis will trigger a 100% refund of {amount_str} and post a notification to their user space."):
                conn = get_conn()
                c = conn.cursor()
                try:
                    # Retrieve user ID and passenger count
                    c.execute("SELECT user_id, passenger_count FROM bookings WHERE pnr=?", (pnr_val,))
                    u_id, p_cnt = c.fetchone()

                    # 1. Update Booking status and Refund
                    c.execute("""
                        UPDATE bookings 
                        SET status='Cancelled', cancellation_date=datetime('now'), refund_amount=? 
                        WHERE pnr=?
                    """, (amt, pnr_val))

                    # 2. Promote from Waiting List if any, otherwise return seat count to Flight capacity
                    c.execute("SELECT user_id, id FROM waiting_list WHERE flight_id=? AND status='Waiting' ORDER BY queue_pos LIMIT 1", (fid,))
                    next_in_line = c.fetchone()
                    
                    if next_in_line:
                        next_user_id, wait_id = next_in_line
                        c.execute("UPDATE waiting_list SET status='Promoted' WHERE id=?", (wait_id,))
                        c.execute("INSERT INTO notifications(user_id, title, message) VALUES(?,?,?)", 
                                  (next_user_id, "Flight Seat Available", f"Good news! You have been promoted from the waiting list for Flight {fid}. Your seat has been secured."))
                    else:
                        c.execute("UPDATE flights SET available_seats = available_seats + ? WHERE id=?", (p_cnt, fid))

                    # Retrieve alternative flights list for notification
                    c.execute("SELECT source, destination FROM flights WHERE id=?", (fid,))
                    f_route = c.fetchone()
                    alt_flights_msg = ""
                    if f_route:
                        f_src, f_dst = f_route
                        c.execute("""
                            SELECT flight_no, departure_date, departure_time 
                            FROM flights 
                            WHERE source=? AND destination=? AND status NOT IN ('Cancelled', 'Completed') AND id != ?
                            LIMIT 3
                        """, (f_src, f_dst, fid))
                        alts = c.fetchall()
                        if alts:
                            alt_flights_msg = "\n\nAvailable alternative flights you can book:\n" + "\n".join(
                                f"• Flight {r_alt[0]} departing {r_alt[1]} at {r_alt[2]}" for r_alt in alts
                            ) + "\n\nPlease visit the search page to book."
                        else:
                            alt_flights_msg = "\n\nCurrently, there are no other active flights scheduled for this route. Please await support or administrative reallocation updates."

                    # 3. Insert notification for target passenger
                    notif_msg = f"🚨 Emergency Booking Cancellation Notice:\n\nYour booking for flight {fid} ({fno}) under PNR: {pnr_val} has been cancelled by the airline administrator due to an emergency. A full refund of INR {amt:,.2f} has been processed back to your original payment method.{alt_flights_msg}"
                    c.execute("INSERT INTO notifications (user_id, title, message) VALUES (?, ?, ?)", 
                              (u_id, "Emergency Booking Cancellation", notif_msg))

                    conn.commit()
                    messagebox.showinfo("Success", f"PNR {pnr_val} emergency cancellation completed. 100% refund of INR {amt:,.2f} processed.")
                    refresh_table(search_var.get().strip())
                    
                    if f_route and messagebox.askyesno("Recommend Alternative", "Would you like to select and recommend an alternative flight destination schedule to the passenger?"):
                        # Open a Toplevel popup
                        rec_diag = tk.Toplevel(self)
                        rec_diag.title("Recommend Alternative Flight")
                        rec_diag.geometry("550x260")
                        rec_diag.configure(bg=BG)
                        rec_diag.transient(self)
                        rec_diag.grab_set()

                        tk.Label(rec_diag, text=f"Select Alternative Flight to same destination ({f_dst}):", font=FONT_BODY, fg=TEXT, bg=BG).pack(pady=(15, 5))

                        # Fetch active flights on the same route
                        conn_rec = get_conn()
                        c_rec = conn_rec.cursor()
                        c_rec.execute("""
                            SELECT id, flight_no, departure_date, departure_time, base_price 
                            FROM flights 
                            WHERE source=? AND destination=? AND status NOT IN ('Cancelled', 'Completed') AND id != ?
                        """, (f_src, f_dst, fid))
                        rec_flights = c_rec.fetchall()
                        conn_rec.close()

                        rec_map = {}
                        rec_options = []
                        for alt_id, alt_fno, alt_date, alt_time, alt_price in rec_flights:
                            opt_str = f"{alt_id} ({alt_fno}) - Departure: {alt_date} {alt_time} | Price: INR {alt_price:,.2f}"
                            rec_options.append(opt_str)
                            rec_map[opt_str] = (alt_id, alt_fno, alt_date, alt_time, alt_price)

                        if rec_options:
                            combo_rec = ttk.Combobox(rec_diag, values=rec_options, font=FONT_BODY, state="readonly", width=50)
                            combo_rec.pack(pady=10)
                            combo_rec.current(0)

                            def send_recommendation():
                                chosen_opt = combo_rec.get()
                                if not chosen_opt:
                                    messagebox.showerror("Error", "Please select a flight to recommend.")
                                    return
                                alt_id, alt_fno, alt_date, alt_time, alt_price = rec_map[chosen_opt]
                                
                                conn_ins = get_conn()
                                c_ins = conn_ins.cursor()
                                try:
                                    notif_msg = (
                                        f"✈ Recommended Alternative Flight:\n\n"
                                        f"Following the emergency cancellation of booking PNR {pnr_val}, the administrator recommends the following alternate flight to {f_dst}:\n\n"
                                        f"• Flight: {alt_fno} (ID: {alt_id})\n"
                                        f"• Schedule: departing {alt_date} at {alt_time}\n"
                                        f"• Base Price: INR {alt_price:,.2f}\n\n"
                                        f"Please navigate to the Flight Search page to book this recommended flight."
                                    )
                                    c_ins.execute("INSERT INTO notifications (user_id, title, message) VALUES (?, ?, ?)", 
                                                   (u_id, "Recommended Alternative Flight", notif_msg))
                                    conn_ins.commit()
                                    messagebox.showinfo("Success", f"Recommendation for flight {alt_id} successfully sent to passenger.")
                                    rec_diag.destroy()
                                except Exception as ex:
                                    messagebox.showerror("Error", f"Failed to send recommendation: {str(ex)}")
                                finally:
                                    conn_ins.close()

                            btn_send = tk.Button(rec_diag, text="⚡ SEND RECOMMENDATION", command=send_recommendation, bg=SUCCESS, fg="white", font=("Segoe UI", 11, "bold"), relief="flat", cursor="hand2", pady=8)
                            btn_send.pack(pady=15)
                        else:
                            tk.Label(rec_diag, text=f"⚠️ No active alternative flights scheduled from {f_src} to {f_dst}.", font=FONT_BODY, fg=WARNING, bg=BG).pack(pady=10)
                            tk.Button(rec_diag, text="Close", command=rec_diag.destroy, bg=BORDER, fg=TEXT, font=FONT_SMALL, relief="flat", cursor="hand2", padx=15, pady=6).pack(pady=10)
                except Exception as ex:
                    conn.rollback()
                    messagebox.showerror("Error", f"Failed to execute emergency cancellation: {str(ex)}")
                finally:
                    conn.close()

        tk.Label(cp, text="⚠️ Emergency Control Zone: Triggering cancellation voids booking and issues full passenger refund.", fg=WARNING, bg=CARD, font=FONT_SMALL).pack(side="left")
        tk.Button(cp, text="🚨 EMERGENCY CANCEL BOOKING", command=do_emergency_cancel, bg=DANGER, fg="white", font=("Segoe UI", 11, "bold"), relief="flat", cursor="hand2", padx=20, pady=8).pack(side="right")

    def show_emergency_flight_builder(self, parent_window, src, dst, dep_date, dep_time, base_price, capacity, airline, on_success, cancelled_fid=None):
        builder = tk.Toplevel(parent_window)
        builder.title("➕ Create Emergency Flight Dispatch")
        builder.geometry("600x650")
        builder.configure(bg=BG)
        builder.transient(parent_window)
        builder.grab_set()

        # Title
        tk.Label(builder, text="➕ CREATE EMERGENCY FLIGHT DISPATCH", font=("Segoe UI", 14, "bold"), fg=TEXT, bg=BG).pack(pady=15)

        form = tk.Frame(builder, bg=CARD, padx=20, pady=20, highlightthickness=1, highlightbackground=BORDER)
        form.pack(fill="both", expand=True, padx=20, pady=10)

        # Pre-filled read-only values / auto generation
        import random
        rand_id = f"EF{random.randint(10000, 99999)}"
        rand_no = f"EF{random.randint(100, 999)}"

        try:
            dep_dt = datetime.strptime(f"{dep_date} {dep_time}", "%d/%m/%Y %H:%M")
            arr_dt = dep_dt + timedelta(hours=2)
            arr_date_val = arr_dt.strftime("%d/%m/%Y")
            arr_time_val = arr_dt.strftime("%H:%M")
        except Exception:
            arr_date_val = dep_date
            arr_time_val = dep_time

        # Fields:
        fields = [
            ("Flight ID (Auto)", "fid", rand_id, True),
            ("Flight Number (Auto)", "fno", rand_no, True),
            ("Airline Operator", "airline", airline, False),
            ("Source Hub (Locked)", "src", src, True),
            ("Destination Hub (Locked)", "dst", dst, True),
            ("Departure Date (DD/MM/YYYY)", "dep_date", dep_date, False),
            ("Departure Time (HH:MM)", "dep_time", dep_time, False),
            ("Arrival Date (DD/MM/YYYY)", "arr_date", arr_date_val, False),
            ("Arrival Time (HH:MM)", "arr_time", arr_time_val, False),
            ("Base Price (INR)", "price", str(base_price), False),
            ("Capacity (Seats)", "capacity", str(capacity), False),
            ("Aircraft Model", "aircraft", "EF101", False)
        ]

        entries = {}
        row_idx = 0
        for label_text, key, default_val, is_readonly in fields:
            tk.Label(form, text=label_text, bg=CARD, fg=TEXT_DIM, font=FONT_SMALL).grid(row=row_idx, column=0, sticky="w", pady=(6,0))
            
            ent = tk.Entry(form, font=FONT_BODY, bg=BG, fg=TEXT, insertbackground=TEXT, relief="flat")
            ent.insert(0, default_val)
            if is_readonly:
                ent.config(state="readonly")
            ent.grid(row=row_idx+1, column=0, sticky="ew", pady=(2,4), ipady=3)
            entries[key] = ent
            row_idx += 2

        form.columnconfigure(0, weight=1)

        def commit_emergency_flight():
            fid = entries["fid"].get().strip().upper()
            fno = entries["fno"].get().strip().upper()
            air = entries["airline"].get().strip()
            ent_src = entries["src"].get().strip().title()
            ent_dst = entries["dst"].get().strip().title()
            d_date = entries["dep_date"].get().strip()
            d_time = entries["dep_time"].get().strip()
            a_date = entries["arr_date"].get().strip()
            a_time = entries["arr_time"].get().strip()
            prc = entries["price"].get().strip()
            cap = entries["capacity"].get().strip()
            ac_model = entries["aircraft"].get().strip().upper()

            if not (fid and fno and air and ent_src and ent_dst and d_date and d_time and a_date and a_time and prc and cap and ac_model):
                messagebox.showerror("Error", "All fields are required to dispatch emergency flight.")
                return

            if not (re.match(r"^[A-Z\d]+$", fid) and re.match(r"^[A-Z\d]+$", fno)):
                messagebox.showerror("Error", "ID/No constraints not met. Characters and digits only.")
                return

            try:
                d1 = datetime.strptime(f"{d_date} {d_time}", "%d/%m/%Y %H:%M")
                d2 = datetime.strptime(f"{a_date} {a_time}", "%d/%m/%Y %H:%M")
                if d1 >= d2:
                    messagebox.showerror("Constraint Error", "Arrival must be after Departure.")
                    return
                diff = d2 - d1
                dh, dm = (diff.seconds // 3600 + diff.days * 24), (diff.seconds % 3600) // 60
                dur_str = f"{dh}h {dm}m"
            except Exception as e:
                messagebox.showerror("Format Error", "Invalid Date/Time formats. Use DD/MM/YYYY and HH:MM.")
                return

            try:
                capacity_int = int(cap)
                price_float = float(prc)
            except ValueError:
                messagebox.showerror("Format Error", "Capacity and Price must be numeric values.")
                return

            conn = get_conn()
            c = conn.cursor()
            try:
                c.execute("""
                    INSERT INTO flights (id, flight_no, airline, source, destination, departure_date, departure_time, 
                                         arrival_date, arrival_time, duration, available_seats, total_seats, base_price, aircraft, status)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Scheduled')
                """, (fid, fno, air, ent_src, ent_dst, d_date, d_time, a_date, a_time, dur_str, capacity_int, capacity_int, price_float, ac_model))

                # Notify affected passengers of the cancelled flight that a new alternative is available
                if cancelled_fid:
                    c.execute("SELECT DISTINCT user_id FROM bookings WHERE flight_id=?", (cancelled_fid,))
                    passengers = c.fetchall()
                    for (uid,) in passengers:
                        msg = f"✈ Alternative Flight Available:\n\nA new emergency flight {fid} ({fno}) has been scheduled by the administrator on your route from {ent_src} to {ent_dst}.\n\nDeparture Schedule: {d_date} at {d_time}\nArrival Schedule: {a_date} at {a_time}\nBase Price: INR {price_float:,.2f}.\n\nYou can request reallocation or book directly."
                        c.execute("INSERT INTO notifications (user_id, title, message) VALUES (?, ?, ?)", 
                                  (uid, "Alternative Flight Vector Scheduled", msg))

                conn.commit()

                if Workbook:
                    try:
                        wb = openpyxl.load_workbook(EXCEL_PATH)
                        wb.active.append([fid, fno, air, ent_src, ent_dst, d_date, d_time, a_date, a_time, price_float, capacity_int, ac_model])
                        wb.save(EXCEL_PATH)
                    except: pass

                messagebox.showinfo("Success", f"Emergency flight {fid} successfully scheduled and synced.")
                builder.destroy()
                if on_success:
                    on_success()
            except sqlite3.IntegrityError:
                messagebox.showerror("Identity Conflict", "System node ID already registered.")
            except Exception as e:
                messagebox.showerror("Database Error", f"Failed to save flight: {str(e)}")
            finally:
                conn.close()

        tk.Button(builder, text="⚡ CONFIRM & DEPLOY EMERGENCY FLIGHT", command=commit_emergency_flight, bg=SUCCESS, fg="white", font=("Segoe UI", 12, "bold"), relief="flat", cursor="hand2", pady=10).pack(fill="x", padx=20, pady=(0,15))

# ─────────────────────────────────────────────────────────────────────────────
# APPLICATION INSTANTIATION PROCESS LAYER
# ─────────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    init_db()
    app = AuthWindow()
    app.mainloop()