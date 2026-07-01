#!/usr/bin/env python3
import os, json, io, zipfile, secrets, re, threading, time, uuid, copy
from pathlib import Path
from flask import Flask, render_template, request, session, jsonify, send_file, redirect, url_for
import requests
from openpyxl import Workbook
from bs4 import BeautifulSoup
from dotenv import load_dotenv
try:
    from PIL import Image as PILImage
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

load_dotenv()

# Allow OAuth over HTTP for local development
os.environ.setdefault("OAUTHLIB_INSECURE_TRANSPORT", "1")

try:
    from google.oauth2.credentials import Credentials
    from google.auth.transport.requests import Request as GoogleRequest
    from google_auth_oauthlib.flow import Flow
    from googleapiclient.discovery import build
    from googleapiclient.http import MediaIoBaseUpload
    GOOGLE_AVAILABLE = True
except ImportError:
    GOOGLE_AVAILABLE = False

import sqlite3

app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', secrets.token_hex(32))

SESSIONS = {}  # sid -> session data
SESSIONS_LOCK = threading.Lock()
DB_PATH = Path(__file__).parent / "library.db"

def init_db():
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS library (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                address TEXT,
                brand_slug TEXT,
                building_name TEXT,
                price INTEGER,
                lat REAL,
                lng REAL,
                source_url TEXT,
                image_urls TEXT,
                drive_folder_url TEXT,
                added_at TEXT DEFAULT (datetime('now')),
                provider_name TEXT
            )
        """)
        conn.commit()

init_db()

GOOGLE_SCOPES = [
    'https://www.googleapis.com/auth/drive.file',
    'https://www.googleapis.com/auth/drive.metadata.readonly',
]

# ── IWG Centre CDN Ref Mapping (corrected) ──────────────────────────────────
IWG_CENTRES = [
    (109, "Tower 42"), (128, "Mayfair Berkeley Square"), (166, "Croydon Lansdowne Road"),
    (316, "Chiswick Park"), (680, "Hamilton House Euston"), (849, "London Bridge More London"),
    (1350, "Barking"), (1420, "Liverpool Street New Broad Street House"),
    (1609, "The Gherkin"), (1612, "Canary Wharf 1 Canada Square"),
    (1619, "Heathrow Bath Road"), (1698, "380 Wellington Street"),
    (2212, "Regent Street St James's"), (2312, "Twickenham"),
    (2316, "Paddington Sheldon Square"), (2317, "Fleet Street"),
    (2319, "Strand Charing Cross"), (2326, "Kings Cross"),
    (2327, "Bloomsbury Square"), (2329, "Tottenham Court Road"),
    (2334, "Victoria Grosvenor Gardens"), (2561, "Stockley Park"),
    (2735, "Euston Station"), (2740, "Fenchurch Street"),
    (3066, "Blackfriars"), (3089, "Kensington High Street"),
    (3521, "Oxford Street"), (3601, "London Bridge The News Building"),
    (3692, "Paddington Kingdom Street"), (3762, "Piccadilly"),
    (3768, "Mayfair Hanover Square"), (3770, "Marble Arch"),
    (3776, "Old Street"), (3777, "Vauxhall"), (3780, "79 College Road"),
    (4179, "Liverpool Street St Mary Axe"), (4377, "Causeway House"),
    (4395, "Park Royal"), (4457, "Lewisham High Street"),
    (4638, "Charter Building"), (4640, "Croydon Interchange House"),
    (4693, "Fitzrovia"), (4699, "Hammersmith The Foundry"),
    (4752, "Angel Islington"), (4886, "Covent Garden St Martin's Lane"),
    (4891, "Shoreditch"), (4947, "Vision 25"), (4948, "Battersea Power Station"),
    (4960, "Bromley Town Centre"), (5081, "Euston Warren Street"),
    (5099, "Ealing"), (5164, "Farringdon"), (5167, "Canary Wharf Cabot Square"),
    (5239, "Victoria Station"), (5315, "100 Bishopsgate"),
    (5417, "Southgate"), (5471, "Sutton Point"),
    (5544, "Cannon Street Station"), (5549, "Clubhouse Holborn"),
    (5551, "Clubhouse St James"), (5560, "Baker Street"),
    (5635, "White City"), (5753, "West Kensington"),
    (5875, "City North West Place"), (6055, "141-142 Lower Marsh"),
    (7051, "6 Liddell Place"), (7122, "Olympia"), (7315, "Sabichi House"),
    (7397, "Kangley Bridge Road"), (7460, "12 Hammersmith Grove"),
    (7624, "Putney"), (7731, "HomeWork Southfields"), (7733, "HomeWork Fulham"),
    (8226, "Highbury & Islington"), (8411, "Sugar House Island"),
    (8514, "Camden"), (8627, "Sterling House"),
    (10307, "98 Theobalds Road"), (10528, "Copper House"),
    (10549, "186 Brent Crescent"), (10560, "39 Fitzroy Square"),
    (10576, "The Conductor"), (10681, "Spencer House"),
]

IWG_REF_BY_NAME = {name.lower(): ref for ref, name in IWG_CENTRES}

SPACES_NAMES = {"vision 25", "the conductor", "sugar house island", "white city",
                "battersea power station", "paddington sheldon square"}
SIGNATURE_NAMES = {"spencer house", "sterling house", "regent street st james's",
                   "mayfair hanover square"}
CLUBHOUSE_NAMES = {"clubhouse holborn", "clubhouse st james"}
HOMEWORK_NAMES = {"homework southfields", "homework fulham"}
HQ_NAMES = {"sabichi house"}

# ── Amenity text → child slug mapping ───────────────────────────────────────
# Each entry: (phrase, [slug, ...])
# One phrase can map to MULTIPLE child slugs — be liberal, better to over-include.
# ONLY CHILD-level slugs from myHQApp.amenities.csv. NEVER use parent slugs.
AMENITY_TEXT_MAP = [
    # Internet / connectivity
    ("leased line", ["lan"]), ("lease line", ["lan"]), ("broadband", ["lan"]),
    ("high speed internet", ["lan", "wifi"]), ("high-speed internet", ["lan", "wifi"]),
    ("wired internet", ["lan"]), ("ethernet", ["lan"]), ("lan", ["lan"]),
    ("wifi", ["wifi"]), ("wi-fi", ["wifi"]), ("wireless internet", ["wifi", "lan"]),
    ("internet", ["lan", "wifi"]),
    # Charging / power
    ("plug point", ["charging"]), ("power point", ["charging"]),
    ("charging point", ["charging"]), ("charging socket", ["charging"]),
    ("charging", ["charging"]),
    ("power backup", ["power-backup"]), ("ups backup", ["power-backup"]),
    ("generator", ["power-backup"]), ("backup power", ["power-backup"]),
    # Meetings — be liberal: mention of meetings adds multiple room types
    ("conference room", ["conference-room", "meeting-rooms"]),
    ("board room", ["conference-room", "meeting-rooms"]),
    ("boardroom", ["conference-room", "meeting-rooms"]),
    ("conference facility", ["conference-room", "meeting-rooms"]),
    ("meeting room", ["meeting-rooms", "conference-room"]),
    ("meeting space", ["meeting-rooms"]),
    ("training room", ["training-room"]),
    ("training facility", ["training-room"]),
    ("brainstorming room", ["brainstorming-room"]),
    ("ideation room", ["brainstorming-room"]),
    ("collaboration room", ["brainstorming-room", "meeting-rooms"]),
    ("event space", ["event-space"]), ("event hall", ["event-space"]),
    ("event area", ["event-space"]),
    ("phone booth", ["phone-booth"]), ("phone pod", ["phone-booth"]),
    ("call pod", ["phone-booth"]), ("privacy pod", ["phone-booth"]),
    ("call booth", ["phone-booth"]),
    # Break / social spaces
    ("breakout area", ["breakout-recreational-area", "lounge-area"]),
    ("recreational area", ["breakout-recreational-area"]),
    ("games room", ["breakout-recreational-area"]),
    ("games area", ["breakout-recreational-area"]),
    ("ping pong", ["breakout-recreational-area"]),
    ("table tennis", ["breakout-recreational-area"]),
    ("pool table", ["breakout-recreational-area"]),
    ("foosball", ["breakout-recreational-area"]),
    ("nap room", ["breakout-recreational-area"]),
    ("sleeping pod", ["breakout-recreational-area"]),
    ("lounge area", ["lounge-area"]), ("lounge", ["lounge-area"]),
    ("common area", ["lounge-area", "breakout-recreational-area"]),
    ("social area", ["lounge-area"]),
    ("outdoor seating", ["outdoor-seating", "outdoor-space"]),
    ("roof terrace", ["outdoor-seating", "outdoor-space"]),
    ("rooftop terrace", ["outdoor-seating", "outdoor-space"]),
    ("terrace seating", ["outdoor-seating", "outdoor-space"]),
    ("outdoor space", ["outdoor-space", "outdoor-seating"]),
    ("terrace", ["outdoor-space", "outdoor-seating"]),
    ("garden", ["outdoor-space"]), ("courtyard", ["outdoor-space"]),
    ("outdoor area", ["outdoor-space"]),
    ("nursing room", ["nursing-room"]), ("mothers room", ["nursing-room"]),
    ("lactation room", ["nursing-room"]),
    ("library", ["library"]),
    # Food & drink — liberal: cafe mention adds coffee + tea + onsite-cafe
    ("cafeteria", ["cafeteria", "coffee", "tea"]),
    ("canteen", ["cafeteria", "coffee", "tea"]),
    ("kitchen", ["kitchen"]), ("kitchenette", ["kitchen", "pantry-area"]),
    ("onsite cafe", ["onsite-cafe", "coffee", "tea"]),
    ("on-site cafe", ["onsite-cafe", "coffee", "tea"]),
    ("cafe on site", ["onsite-cafe", "coffee", "tea"]),
    ("coffee shop", ["onsite-cafe", "coffee", "tea"]),
    ("cafe", ["onsite-cafe", "coffee", "tea"]),
    # Tea & coffee — ALWAYS add both coffee and tea together
    ("tea/coffee", ["coffee", "tea", "tea-coffee-snacks"]),
    ("tea & coffee", ["coffee", "tea", "tea-coffee-snacks"]),
    ("tea and coffee", ["coffee", "tea", "tea-coffee-snacks"]),
    ("coffee and tea", ["coffee", "tea", "tea-coffee-snacks"]),
    ("hot drinks", ["coffee", "tea", "tea-coffee-snacks"]),
    ("beverage station", ["coffee", "tea", "tea-coffee-snacks"]),
    ("refreshments", ["coffee", "tea", "snacks-drinks"]),
    ("beverages", ["coffee", "tea", "tea-coffee-snacks"]),
    ("coffee machine", ["coffee", "tea"]), ("espresso", ["coffee"]),
    ("barista", ["coffee", "tea"]),
    ("coffee", ["coffee"]), ("tea", ["tea"]),
    ("beer", ["beer-wine"]), ("wine", ["beer-wine"]),
    ("alcohol", ["beer-wine"]), ("bar ", ["beer-wine"]),
    ("snacks", ["snacks-drinks"]), ("vending machine", ["snacks-drinks"]),
    ("packaged drinks", ["snacks-drinks"]),
    ("lunch", ["lunch"]), ("meal", ["lunch"]), ("buffet", ["lunch"]),
    ("nearby eateries", ["nearby-eateries"]),
    ("restaurants nearby", ["nearby-eateries"]),
    ("food nearby", ["nearby-eateries"]),
    ("pantry", ["pantry-area", "coffee", "tea"]),
    ("tea point", ["pantry-area", "tea", "coffee"]),
    ("coffee point", ["pantry-area", "coffee", "tea"]),
    ("water cooler", ["water"]), ("mineral water", ["water"]),
    ("filtered water", ["water"]), ("water", ["water"]),
    # Washrooms
    ("separate washroom", ["separate-washroom"]),
    ("separate toilet", ["separate-washroom"]),
    ("his and hers", ["separate-washroom"]),
    ("male and female washroom", ["separate-washroom"]),
    ("washroom", ["separate-washroom"]),
    ("restroom", ["separate-washroom"]),
    ("toilet", ["unisex-washroom"]),
    ("bathroom", ["unisex-washroom"]),
    ("washroom in complex", ["washroom-in-complex"]),
    ("washroom nearby", ["washroom-in-complex"]),
    # Fitness / wellness
    ("fitness centre", ["fitness-centre", "gym"]),
    ("fitness center", ["fitness-centre", "gym"]),
    ("fitness room", ["fitness-centre", "gym"]),
    ("fitness studio", ["fitness-centre", "gym"]),
    ("gym", ["gym", "fitness-centre"]),
    ("gymnasium", ["gym", "fitness-centre"]),
    ("workout room", ["gym"]),
    ("wellness centre", ["wellness-centre", "wellness-room"]),
    ("wellness center", ["wellness-centre", "wellness-room"]),
    ("meditation", ["wellness-centre"]),
    ("prayer room", ["wellness-centre"]),
    ("wellness room", ["wellness-room"]),
    ("wellness", ["wellness-centre", "wellness-room"]),
    ("shower", ["showers"]), ("changing room", ["showers"]),
    ("bike storage", ["bike-storage"]),
    ("cycle storage", ["bike-storage"]),
    ("bicycle storage", ["bike-storage"]),
    ("cycle rack", ["bike-storage"]),
    ("bike rack", ["bike-storage"]),
    # Security / safety
    ("security personnel", ["security-personnel"]),
    ("security guard", ["security-personnel"]),
    ("security staff", ["security-personnel"]),
    ("cctv", ["security-personnel"]),
    ("24 hour security", ["security-personnel", "24-7-access"]),
    ("smoke alarm", ["smoke-alarm"]),
    ("fire alarm", ["smoke-alarm"]),
    ("fire extinguisher", ["fire-extinguisher"]),
    ("fire safety", ["fire-extinguisher", "smoke-alarm"]),
    ("first aid", ["first-aid-kit"]),
    ("first-aid", ["first-aid-kit"]),
    # Accessibility
    ("passenger lift", ["lift"]), ("elevator", ["lift"]), ("lift", ["lift"]),
    ("wheelchair ramp", ["ramp", "lift"]),
    ("wheelchair", ["ramp"]),
    ("disabled access", ["ramp", "lift"]),
    ("differently abled", ["ramp"]),
    ("accessible", ["ramp", "lift"]),
    # 24/7 access — multiple phrasings
    ("24/7 access", ["24-7-access"]),
    ("24/7", ["24-7-access"]),
    ("24 hour access", ["24-7-access"]),
    ("24-hour access", ["24-7-access"]),
    ("round the clock", ["24-7-access"]),
    ("always open", ["24-7-access"]),
    ("24 hours a day", ["24-7-access"]),
    ("always accessible", ["24-7-access"]),
    # HVAC / environment
    ("air conditioning", ["air-conditioner"]),
    ("air conditioner", ["air-conditioner"]),
    ("air con", ["air-conditioner"]),
    ("hvac", ["air-conditioner"]),
    ("a/c", ["air-conditioner"]),
    ("air filter", ["air-filters"]),
    ("air purifier", ["air-filters"]),
    # Parking — generic "parking" adds BOTH two-wheeler and four-wheeler
    ("two wheeler parking", ["two-wheeler-parking"]),
    ("2 wheeler parking", ["two-wheeler-parking"]),
    ("two-wheeler parking", ["two-wheeler-parking"]),
    ("motorbike parking", ["two-wheeler-parking"]),
    ("motorcycle parking", ["two-wheeler-parking"]),
    ("bicycle parking", ["two-wheeler-parking", "bike-storage"]),
    ("four wheeler parking", ["four-wheeler-parking"]),
    ("4 wheeler parking", ["four-wheeler-parking"]),
    ("four-wheeler parking", ["four-wheeler-parking"]),
    ("car parking", ["four-wheeler-parking"]),
    ("car park", ["four-wheeler-parking"]),
    ("vehicle parking", ["four-wheeler-parking", "two-wheeler-parking"]),
    ("parking available", ["four-wheeler-parking", "two-wheeler-parking"]),
    ("parking", ["four-wheeler-parking", "two-wheeler-parking"]),
    # Transport
    ("metro connectivity", ["metro"]),
    ("metro station", ["metro"]),
    ("tube station", ["metro"]),
    ("underground station", ["metro"]),
    ("metro", ["metro"]), ("tube", ["metro"]),
    ("shuttle", ["shuttle"]), ("shuttle bus", ["shuttle"]),
    ("bus stop", ["bus"]), ("bus", ["bus"]),
    ("rental bike", ["rental-bikes"]),
    ("cycle hire", ["rental-bikes"]),
    ("santander cycle", ["rental-bikes"]),
    ("lime bike", ["rental-bikes"]),
    ("electric scooter", ["rental-bikes"]),
    ("rental cycle", ["rental-bikes"]),
    # Building services
    # reception / mail-handling / concierge intentionally omitted — unsupported for DEDICATED product
    ("locker", ["lockers"]),
    ("storage space", ["storage-space"]),
    ("personal storage", ["storage-space"]),
    ("storage", ["storage-space"]),
    # Work equipment
    ("printer/scanner", ["printer-scanner", "printer"]),
    ("print and scan", ["printer-scanner", "printer"]),
    ("scanner", ["printer-scanner"]),
    ("printer", ["printer"]),
    ("printing", ["printer"]),
    ("photocopier", ["printer"]),
    ("stationery", ["stationery"]),
    ("office supplies", ["stationery"]),
    ("standing desk", ["chairs-desks"]),
    ("sit stand", ["chairs-desks"]),
    ("ergonomic", ["chairs-desks"]),
    ("chairs and desks", ["chairs-desks"]),
    ("furniture", ["chairs-desks"]),
    # Nature / misc
    ("indoor plant", ["indoor-plants"]),
    ("biophilic", ["indoor-plants"]),
    ("greenery", ["indoor-plants"]),
    ("plants", ["indoor-plants"]),
    ("pet friendly", ["pet-friendly"]),
    ("pets allowed", ["pet-friendly"]),
    ("dogs allowed", ["pet-friendly"]),
    ("pets welcome", ["pet-friendly"]),
    ("call forwarding", ["call-forwarding"]),
]

# PARENT slug guard — never let these into output even if somehow detected
PARENT_SLUGS = {
    "parking-parent", "washrooms-parent", "food-eateries-parent", "beverages-parent",
    "break-rooms-parent", "meeting-rooms-parent", "chairs-desks-parent", "electricity-parent",
    "accessibility-parent", "hvac-parent", "printer-parent", "stationery-parent",
    "storage-parent", "public-transport-parent", "air-purifiers-parent", "pet-friendly-parent",
    "indoor-plants-parent", "safety-control-parent", "internet-parent", "call-forwarding-parent",
    "phone-booth-parent", "building-services-parent", "commuter-facilities-parent",
}

# Slugs that ARE child amenities but are NOT supported for the DEDICATED product type.
# Using these causes "Invalid value in amenitySlug — unsupported product" on upload.
# Source: building-services-parent and commuter-facilities-parent have no supportedProducts configured.
DEDICATED_UNSUPPORTED_SLUGS = {
    "reception", "mail-handling", "concierge",   # building-services-parent — confirmed broken (screenshot)
}

# All valid CHILD slugs in display order — used for amenity chips UI and output validation
APPROVED_AMENITIES = [
    # Connectivity
    ("lan", "LAN"),
    ("wifi", "Wifi"),
    ("charging", "Charging"),
    ("power-backup", "Power Backup"),
    # Meetings
    ("meeting-rooms", "Meeting Rooms"),
    ("conference-room", "Conference Room"),
    ("brainstorming-room", "Brainstorming Room"),
    ("training-room", "Training Room"),
    ("event-space", "Event Space"),
    ("phone-booth", "Phone Booth"),
    # Break & social
    ("breakout-recreational-area", "Breakout & Recreational Area"),
    ("lounge-area", "Lounge Area"),
    ("outdoor-seating", "Outdoor Seating"),
    ("outdoor-space", "Outdoor Space"),
    ("nursing-room", "Nursing Room"),
    ("library", "Library"),
    # Food & drink
    ("cafeteria", "Cafeteria"),
    ("kitchen", "Kitchen"),
    ("onsite-cafe", "Onsite Café"),
    ("pantry-area", "Pantry Area"),
    ("tea-coffee-snacks", "Tea/Coffee & Snacks"),
    ("coffee", "Coffee"),
    ("tea", "Tea"),
    ("water", "Water"),
    ("beer-wine", "Beer & Wine"),
    ("snacks-drinks", "Snacks & Drinks"),
    ("lunch", "Lunch"),
    ("nearby-eateries", "Nearby Eateries"),
    # Washrooms
    ("separate-washroom", "Separate Washroom"),
    ("unisex-washroom", "Single Washroom"),
    ("washroom-in-complex", "Washroom Near Premise"),
    # Fitness & wellness
    ("gym", "Gym"),
    ("fitness-centre", "Fitness Centre"),
    ("wellness-centre", "Wellness Centre"),
    ("wellness-room", "Wellness Room"),
    ("showers", "Showers"),
    ("bike-storage", "Bike Storage"),
    # Security & safety
    ("security-personnel", "Security Personnel"),
    ("smoke-alarm", "Smoke Alarms"),
    ("fire-extinguisher", "Fire Extinguisher"),
    ("first-aid-kit", "First Aid Kit"),
    # Accessibility
    ("lift", "Lift"),
    ("ramp", "Differently-abled Friendly"),
    ("24-7-access", "24/7 Access"),
    # Environment
    ("air-conditioner", "Air Conditioners"),
    ("air-filters", "Air Filters"),
    ("indoor-plants", "Indoor Plants"),
    ("pet-friendly", "Pet Friendly"),
    # Parking
    ("two-wheeler-parking", "2 Wheeler Parking"),
    ("four-wheeler-parking", "4 Wheeler Parking"),
    # Transport
    ("metro", "Metro Connectivity"),
    ("shuttle", "Shuttle"),
    ("bus", "Bus"),
    ("rental-bikes", "Rental Cycles/EVs"),
    # Building services
    # reception / mail-handling / concierge removed — unsupported for DEDICATED product
    ("lockers", "Lockers"),
    ("storage-space", "Storage Space"),
    # Work equipment
    ("printer", "Printer"),
    ("printer-scanner", "Printer/Scanner"),
    ("stationery", "Stationery"),
    ("chairs-desks", "Chairs & Desks"),
    ("call-forwarding", "Call Forwarding"),
]
AMENITY_DESC = {slug: desc for slug, desc in APPROVED_AMENITIES}
VALID_CHILD_SLUGS = {slug for slug, _ in APPROVED_AMENITIES}

# Legacy alias — flatten multi-slug entries to first slug for any old call sites
AMENITY_MAP_REGUS = {k: v[0] for k, v in AMENITY_TEXT_MAP}

# ── Hubble amenity slug → myHQ child slug mapping ────────────────────────────
# Maps Hubble's amenity identifiers to one or more myHQ child slugs.
# Only maps to valid CHILD slugs; omits parent slugs and DEDICATED-unsupported ones.
HUBBLE_TO_MYHQ = {
    "coffee-n-tea":    ["coffee", "tea", "tea-coffee-snacks"],
    "phone-booths":    ["phone-booth"],
    "bike-storage":    ["bike-storage"],
    "showers":         ["showers"],
    "pets-allowed":    ["pet-friendly"],
    "disabled-access": ["ramp", "lift"],
    "kitchen":         ["kitchen"],
    "printing":        ["printer", "printer-scanner"],
    "event-space":     ["event-space"],
    "secure-access":   ["security-personnel", "24-7-access"],
    "wifi":            ["wifi", "lan"],
    "roof-terrace":    ["outdoor-space", "outdoor-seating"],
    "terrace":         ["outdoor-space", "outdoor-seating"],
    "24hr-access":     ["24-7-access"],
    "lockers":         ["lockers"],
    "furniture":       ["chairs-desks"],
    "fruit-n-snacks":  ["snacks-drinks", "tea-coffee-snacks"],
    "breakout-space":  ["breakout-recreational-area", "lounge-area"],
    "meeting-rooms":   ["meeting-rooms", "conference-room"],
    "gym":             ["gym", "fitness-centre"],
    "cafe":            ["onsite-cafe", "coffee", "tea"],
    "parking":         ["four-wheeler-parking", "two-wheeler-parking"],
    "outdoor-space":   ["outdoor-space"],
    "outdoor-seating": ["outdoor-seating"],
    "lounge":          ["lounge-area"],
    "storage":         ["storage-space"],
    "security":        ["security-personnel"],
    "air-con":         ["air-conditioner"],
    "accessible":      ["ramp", "lift"],
    "water":           ["water"],
    "snacks":          ["snacks-drinks"],
    "tea":             ["tea"],
    "coffee":          ["coffee"],
    # The following have no myHQ child-amenity equivalent for DEDICATED product:
    "reception":       [],   # unsupported for DEDICATED product
    "concierge":       [],
    "mailing-address": [],
    "trading-address": [],
    "cleaning":        [],
    "events-n-talks":  [],
    "utilities":       [],
}

_HUBBLE_INDEX = None  # lazy-loaded: {(brand_slug, centre_lower): [myHQ_slug, ...]}
_HUBBLE_BASELINE = {"wifi", "power-backup", "lan", "charging"}


def _load_hubble_index():
    """Build an in-memory index from the Hubble CSV: (brand_slug, centre_name_lower) → [myHQ_slugs]."""
    global _HUBBLE_INDEX
    if _HUBBLE_INDEX is not None:
        return _HUBBLE_INDEX
    _HUBBLE_INDEX = {}
    csv_path = os.environ.get("HUBBLE_CSV_PATH") or str(Path(__file__).parent / "hubble_london_inventory.csv")
    try:
        import csv as _csv
        with open(csv_path, newline="", encoding="utf-8-sig") as fh:
            for row in _csv.DictReader(fh):
                hubble_name = row.get("name", "").strip()
                amenity_str = row.get("amenities", "").strip()
                if not hubble_name or not amenity_str:
                    continue
                # Parse "Brand - Area - Centre" or "Brand - Centre"
                parts = [p.strip() for p in hubble_name.split(" - ")]
                if len(parts) < 2:
                    continue
                brand_raw = parts[0]
                brand_slug_h = re.sub(r"[^a-z0-9]+", "-", brand_raw.lower()).strip("-")
                # Build centre name variants to index (last segment, and full non-brand portion)
                centre_variants = {parts[-1].lower()}
                if len(parts) >= 3:
                    centre_variants.add(" ".join(parts[1:]).lower())
                # Translate Hubble amenities → myHQ child slugs
                myhq_slugs = set()
                for ha in amenity_str.split(","):
                    ha = ha.strip().lower()
                    for ms in HUBBLE_TO_MYHQ.get(ha, []):
                        if (ms in VALID_CHILD_SLUGS
                                and ms not in PARENT_SLUGS
                                and ms not in DEDICATED_UNSUPPORTED_SLUGS):
                            myhq_slugs.add(ms)
                # Preserve APPROVED_AMENITIES ordering
                slugs_ordered = [slug for slug, _ in APPROVED_AMENITIES if slug in myhq_slugs]
                for cv in centre_variants:
                    _HUBBLE_INDEX.setdefault((brand_slug_h, cv), slugs_ordered)
    except (FileNotFoundError, OSError, Exception):
        pass
    return _HUBBLE_INDEX


def lookup_hubble_amenities(name, brand_slug):
    """
    Exact-match lookup: given a myHQ space name and brand_slug, return Hubble-derived
    myHQ child amenity slugs. Returns [] if no exact match or no Hubble CSV present.
    Matching requires BOTH brand and centre name to match exactly (case-insensitive).
    """
    index = _load_hubble_index()
    if not index:
        return []
    name_lower = name.strip().lower()
    bs = re.sub(r"[^a-z0-9]+", "-", brand_slug.lower()).strip("-")
    # IWG sub-brand normalisation: all IWG brands share the same Hubble brand bucket "regus"
    iwg_alts = {"spaces", "signature", "clubhouse", "homework", "hq"}
    lookup_brands = [bs]
    if bs in iwg_alts:
        lookup_brands.append("regus")
    for lb in lookup_brands:
        result = index.get((lb, name_lower))
        if result:
            return result
    return []


# ── Popularity score ─────────────────────────────────────────────────────────
# Brand consistency rates derived from the June 2026 scored dataset (275 London spaces).
# Fraction of each brand's spaces with Bayesian-smoothed Google avg > 4.50★.
_BRAND_CONSISTENCY = {
    "uncommon":    1.00, "runway-east": 1.00, "mindspace":   1.00,
    "techspace":   0.83, "x-why":       0.75, "xwhy":        0.75,
    "regus":       0.43, "spaces":      0.43, "signature":   0.43,
    "clubhouse":   0.43, "homework":    0.43, "hq":          0.43,
    "workpad":     0.33, "fora":        0.32, "workspace":   0.12,
    "labs":        0.00,
}
# Price-tier boundaries (tertiles of June 2026 inventory, £/desk/month)
_TIER_BUDGET_MAX = 430
_TIER_MID_MAX    = 629

_POPULARITY_LOOKUP = None  # lazy: {name_lower: popularity_score}


def _load_popularity_lookup():
    """Load pre-computed popularity scores from the scored dataset XLSX."""
    global _POPULARITY_LOOKUP
    if _POPULARITY_LOOKUP is not None:
        return _POPULARITY_LOOKUP
    _POPULARITY_LOOKUP = {}
    xlsx_path = os.environ.get("SCORED_DATASET_PATH") or str(Path(__file__).parent / "live_workspace_data_scored.xlsx")
    try:
        from openpyxl import load_workbook as _lwb
        wb = _lwb(xlsx_path, read_only=True, data_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(min_row=1, values_only=True))
        if not rows:
            return _POPULARITY_LOOKUP
        headers = [str(h).lower().strip() if h else "" for h in rows[0]]
        name_col  = next((i for i, h in enumerate(headers) if h in ("name", "centre_name", "space_name", "slug")), None)
        score_col = next((i for i, h in enumerate(headers) if "popularity" in h), None)
        if name_col is None or score_col is None:
            return _POPULARITY_LOOKUP
        for row in rows[1:]:
            n = row[name_col]
            s = row[score_col]
            if n and s is not None:
                try:
                    _POPULARITY_LOOKUP[str(n).strip().lower()] = int(float(str(s)))
                except (ValueError, TypeError):
                    pass
        wb.close()
    except (FileNotFoundError, OSError, Exception):
        pass
    return _POPULARITY_LOOKUP


def _compute_quality_score(google_rating, google_count, brand_slug):
    """Bayesian-smoothed Google rating (Signal 1, 70%) + brand consistency (Signal 2, 30%)."""
    M, C = 4.50, 25
    n = google_count or 0
    r = float(google_rating or 0.0)
    bayesian = (C * M + n * r) / (C + n) if n > 0 and r > 0 else M
    s_google = max(0.0, min(10.0, (bayesian - 1.0) / 4.0 * 10.0))
    consistency = _BRAND_CONSISTENCY.get(re.sub(r"[^a-z0-9]+", "-", brand_slug.lower()).strip("-"), 0.50)
    s_brand = consistency * 10.0
    return 0.70 * s_google + 0.30 * s_brand


def _quality_to_popularity(quality_score):
    """Map quality score (0–10) → popularity_score (3–9) via raw integer bucketing."""
    raw = max(1, min(10, round(quality_score)))
    return round(3 + (raw - 1) * 6 / 9)


def _get_space_popularity(centre):
    """
    Return popularity_score (3–9) for a centre.
    Priority:
      1. Pre-computed score from scored dataset (exact name match).
      2. Inline quality score using brand consistency + any google data on the centre dict.
      3. Neutral default (5).
    """
    lookup = _load_popularity_lookup()
    score = lookup.get(centre["name"].strip().lower())
    if score is not None:
        return max(3, min(9, int(score)))

    brand_slug = centre.get("brand_slug", "")
    g_rating = centre.get("google_rating") or centre.get("google_avg") or 0.0
    g_count  = centre.get("google_count") or centre.get("google_review_count") or 0
    if brand_slug:
        quality = _compute_quality_score(g_rating, g_count, brand_slug)
        return _quality_to_popularity(quality)

    return 5


def detect_amenities_from_text(text):
    """Map free text (from a sheet header, website page, etc.) to CHILD amenity slugs.
    Liberal: one phrase can add multiple slugs.
    Never adds parent slugs or slugs unsupported for DEDICATED product."""
    lower = text.lower()
    found = set()
    for phrase, slugs in AMENITY_TEXT_MAP:
        if phrase in lower:
            for slug in slugs:
                if (slug in VALID_CHILD_SLUGS
                        and slug not in PARENT_SLUGS
                        and slug not in DEDICATED_UNSUPPORTED_SLUGS):
                    found.add(slug)
    return found

# ── Brand detection ──────────────────────────────────────────────────────────
def detect_brand(name):
    lower = name.lower().strip()
    if lower.startswith("homework") or lower.replace(" ", "") in {h.replace(" ", "") for h in HOMEWORK_NAMES}:
        return ("HomeWork", "homework")
    if lower.startswith("clubhouse") or lower in CLUBHOUSE_NAMES:
        return ("Clubhouse", "clubhouse")
    if lower in SPACES_NAMES:
        return ("Spaces", "spaces")
    if lower in SIGNATURE_NAMES:
        return ("Signature", "signature")
    if lower in HQ_NAMES:
        return ("HQ", "hq")
    return ("Regus", "regus")

def get_cdn_ref(centre_name):
    lower = centre_name.lower().strip()
    return IWG_REF_BY_NAME.get(lower)

# ── Image fetching ───────────────────────────────────────────────────────────
def fetch_cdn_image_urls(ref, max_imgs=12):
    urls = []
    session_req = requests.Session()
    session_req.headers["User-Agent"] = "Mozilla/5.0"
    for i in range(1, max_imgs + 1):
        url = f"https://assets.iwgplc.com/image/upload/f_auto,q_auto,w_1200/CentreImagery/{ref}/{ref}_{i}.jpg"
        try:
            r = session_req.head(url, timeout=8, allow_redirects=True)
            if r.status_code == 200:
                urls.append(url)
            elif r.status_code == 404:
                break
        except Exception:
            break
    return urls

def _resolve_internal_url(url):
    """Convert /api/proxy-image?url=... back to the real external URL for server-side downloads."""
    if url.startswith("/api/proxy-image"):
        from urllib.parse import urlparse, parse_qs
        qs = parse_qs(urlparse(url).query)
        real = qs.get("url", [""])[0]
        return real if real else url
    return url

def download_image_bytes(url):
    url = _resolve_internal_url(url)
    try:
        r = requests.get(url, timeout=15, headers={"User-Agent": "Mozilla/5.0"})
        if r.status_code == 200:
            ct = r.headers.get("content-type", "").lower()
            # Accept if content-type is image/* or if response starts with JPEG/PNG/WebP magic bytes
            is_image = ct.startswith("image/") or r.content[:4] in (
                b'\xff\xd8\xff\xe0', b'\xff\xd8\xff\xe1',  # JPEG
                b'\x89PNG',                                  # PNG
                b'RIFF',                                     # WebP
                b'GIF8',                                     # GIF
            )
            if is_image:
                return r.content
    except Exception:
        pass
    return None

# ── Image URL filtering ──────────────────────────────────────────────────────

_FLOORPLAN_PATTERNS = re.compile(
    r'(floorplan|floor[_\-\s]?plan|floor_map|site[_\-]?plan|layout|blueprint'
    r'|floorplate|typical[_\-]floor|gallery_listing_image_web-floorplan)',
    re.IGNORECASE
)

def _is_floorplan_url(url):
    """Return True if the URL or filename indicates a floorplan/layout image."""
    return bool(_FLOORPLAN_PATTERNS.search(url))

def _filter_space_images(urls):
    """Remove floorplan / layout images, keep only space/interior photos."""
    return [u for u in urls if (u.startswith("http") or u.startswith("/api/")) and not _is_floorplan_url(u)]

# ── HubbleHQ image scraper (fallback for centres with no brand images) ────────

_HUBBLE_NON_SPACE_PATTERNS = re.compile(
    r'(logo|avatar|icon|badge|banner|map|thumbnail|profile|headshot|team|staff'
    r'|partner|sponsor|ad[_\-]|advertisement|placeholder|default[_\-]image)',
    re.IGNORECASE
)

_IMAGE_CDN_HOSTS = re.compile(
    r'(website-files\.com|cloudinary\.com|amazonaws\.com|imgix\.net'
    r'|hubblehq\.com|unsplash\.com|squarespace-cdn\.com|wixstatic\.com'
    r'|cdn\.prod\.|images\.ctfassets\.net)', re.IGNORECASE
)

def _is_space_image_url(url, alt=""):
    """Return True if URL looks like a space/interior photo worth downloading."""
    if _is_floorplan_url(url):
        return False
    if _HUBBLE_NON_SPACE_PATTERNS.search(url):
        return False
    alt_lower = (alt or "").lower()
    if any(w in alt_lower for w in ("logo", "map", "avatar", "icon", "floorplan")):
        return False
    # Accept explicit JPG/JPEG URLs
    if re.search(r'\.jpe?g(\?|$)', url, re.IGNORECASE):
        return True
    # Accept known image CDN hosts even without explicit extension
    # (Webflow, Cloudinary, S3 etc. — verified as images at download time)
    if _IMAGE_CDN_HOSTS.search(url) and not re.search(r'\.(css|js|html|svg|ico|pdf|woff)', url, re.IGNORECASE):
        return True
    return False

# Keep old name as alias used in fetch_hubble_images
_is_hubble_space_image = _is_space_image_url

def _scrape_images_from_page(page_url, max_imgs=10):
    """Scrape space image URLs from any listing page. Returns list of URLs."""
    headers = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36"}
    try:
        r = requests.get(page_url, headers=headers, timeout=12)
        if r.status_code != 200:
            return []
        soup = BeautifulSoup(r.text, "lxml")
        seen = set()
        results = []
        # Priority: gallery/photo containers
        for container in soup.select(
            "[class*='gallery'],[class*='photo'],[class*='slider'],[class*='carousel'],"
            "[class*='image-grid'],[class*='media'],[class*='hero'],[class*='lightbox']"
        ):
            for img in container.find_all("img"):
                for attr in ("data-src", "src"):
                    src = img.get(attr, "")
                    if src and src not in seen and _is_space_image_url(src, img.get("alt", "")):
                        seen.add(src); results.append(src)
            for src_el in container.find_all("source"):
                src = src_el.get("srcset", "").split(",")[0].strip().split(" ")[0]
                if src and src not in seen and _is_space_image_url(src):
                    seen.add(src); results.append(src)
        if results:
            return results[:max_imgs]
        # Fallback: all imgs on page
        for img in soup.find_all("img"):
            for attr in ("data-src", "src"):
                src = img.get(attr, "")
                if src and src not in seen and _is_space_image_url(src, img.get("alt", "")):
                    seen.add(src); results.append(src)
        return results[:max_imgs]
    except Exception:
        return []


# Brand-specific website scrapers keyed by brand_slug
def _fetch_brand_website_images(name, brand_slug, max_imgs=10):
    """
    For brands with known website structures, scrape images directly from their site.
    Returns [] if brand not recognised — falls through to HubbleHQ.
    """
    slug = re.sub(r'[^a-z0-9]+', '-', name.lower()).strip('-')

    if brand_slug in ("x-why", "xwhy", "x+why"):
        url = f"https://www.xandwhy.co.uk/location/{slug}"
        return _scrape_images_from_page(url, max_imgs)

    return []

def fetch_hubble_images(name, brand_slug, max_imgs=10):
    """
    Search HubbleHQ for the exact centre by name+brand, return space image URLs.
    Only called when a centre has zero images from its own brand resources.
    """
    headers = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36"}
    listing_url = None

    # Strategy 1: direct slug URL  e.g. /office-space/london/regus-tower-42
    brand_prefix = brand_slug if brand_slug else "regus"
    slug = re.sub(r'[^a-z0-9]+', '-', name.lower()).strip('-')
    direct_url = f"https://hubblehq.com/office-space/london/{brand_prefix}-{slug}"
    try:
        r = requests.get(direct_url, headers=headers, timeout=10)
        if r.status_code == 200 and "office-space" in r.url:
            listing_url = r.url
    except Exception:
        pass

    # Strategy 2: search endpoint
    if not listing_url:
        try:
            search_q = f"{name} {brand_slug or ''}".strip()
            rs = requests.get(
                "https://hubblehq.com/search",
                params={"query": search_q, "type": "building"},
                headers=headers, timeout=10
            )
            if rs.status_code == 200:
                soup_s = BeautifulSoup(rs.text, "lxml")
                name_words = [w.lower() for w in name.split() if len(w) > 2]
                for a in soup_s.find_all("a", href=True):
                    href = a["href"]
                    if "/office-space/" not in href:
                        continue
                    link_text = a.get_text(" ", strip=True).lower()
                    if sum(1 for w in name_words if w in link_text) >= max(1, len(name_words) // 2):
                        listing_url = ("https://hubblehq.com" + href) if href.startswith("/") else href
                        break
        except Exception:
            pass

    # Strategy 3: slug without brand prefix
    if not listing_url:
        try:
            fallback_url = f"https://hubblehq.com/office-space/london/{slug}"
            r2 = requests.get(fallback_url, headers=headers, timeout=10)
            if r2.status_code == 200 and "office-space" in r2.url:
                listing_url = r2.url
        except Exception:
            pass

    if not listing_url:
        return []

    # Scrape images from the listing page
    try:
        rp = requests.get(listing_url, headers=headers, timeout=12)
        if rp.status_code != 200:
            return []
        soup = BeautifulSoup(rp.text, "lxml")

        # Priority: images inside gallery/photo sections
        gallery_imgs = []
        for container in soup.select(
            "[class*='gallery'], [class*='photo'], [class*='image-grid'], "
            "[class*='slider'], [class*='carousel'], [data-testid*='image'], "
            "[class*='media'], [class*='hero']"
        ):
            for img in container.find_all("img"):
                src = img.get("data-src") or img.get("src") or ""
                alt = img.get("alt", "")
                if src and src.startswith("http") and _is_hubble_space_image(src, alt):
                    gallery_imgs.append(src)

        if gallery_imgs:
            return list(dict.fromkeys(gallery_imgs))[:max_imgs]  # dedupe, keep order

        # Fallback: all <img> tags on the page that pass QC
        all_imgs = []
        for img in soup.find_all("img"):
            src = img.get("data-src") or img.get("src") or ""
            alt = img.get("alt", "")
            if src and src.startswith("http") and _is_hubble_space_image(src, alt):
                all_imgs.append(src)
        return list(dict.fromkeys(all_imgs))[:max_imgs]
    except Exception:
        return []

def normalize_drive_folder_url(url):
    """
    Return a clean Drive folder URL in the exact format myHQ's backend requires:
    https://drive.google.com/drive/folders/FOLDER_ID
    Strips /u/N/ user-account segments and trailing query params.
    """
    if not url:
        return url
    url = url.strip()
    # Remove /u/N/ user-account path segment (e.g. /u/0/ or /u/1/)
    url = re.sub(r'/u/\d+/', '/', url)
    # Extract just the folder ID and rebuild the canonical URL
    m = re.search(r'/folders/([a-zA-Z0-9_-]+)', url)
    if m:
        return f"https://drive.google.com/drive/folders/{m.group(1)}"
    return url


def fetch_drive_folder_images(folder_url, max_imgs=10, drive_service=None):
    """
    List images from a Google Drive folder.
    Prefers Drive API (when drive_service is provided) over HTML scraping.
    Folder must be shared with the authenticated account; "anyone with link" alone
    is not sufficient for the API path.
    Returns /api/proxy-image URLs so the browser loads them without redirect issues.
    """
    folder_url = normalize_drive_folder_url(folder_url)
    folder_id_match = re.search(r'/folders/([a-zA-Z0-9_-]+)', folder_url)
    if not folder_id_match:
        return []
    folder_id = folder_id_match.group(1)

    # ── Strategy A: Drive API (reliable, handles non-public folders) ──────────
    if drive_service and GOOGLE_AVAILABLE:
        try:
            q = (f"'{folder_id}' in parents and trashed=false and "
                 f"(mimeType='image/jpeg' or mimeType='image/png')")
            resp = drive_service.files().list(
                q=q, fields="files(id,name)", pageSize=max_imgs,
                orderBy="name"
            ).execute()
            file_ids = [f["id"] for f in resp.get("files", [])]
            if file_ids:
                download_urls = [f"https://drive.google.com/uc?export=download&id={fid}"
                                 for fid in file_ids[:max_imgs]]
                return [f"/api/proxy-image?url={requests.utils.quote(u, safe='')}"
                        for u in download_urls]
            # API succeeded but folder is empty or has no jpeg/png
            return []
        except Exception as e:
            print(f"[Drive API] folder {folder_id}: {e}")
            # fall through to HTML scraping

    # ── Strategy B: HTML scraping (works for publicly shared folders) ─────────
    import html as html_module
    try:
        r = requests.get(
            f"https://drive.google.com/drive/folders/{folder_id}",
            headers={"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36"},
            timeout=20,
        )
        if r.status_code != 200:
            return []
        text = html_module.unescape(r.text)

        seen = set()
        file_ids = []

        # IDs near image/jpeg or image/png MIME markers in embedded JSON
        for m in re.finditer(r'image/(?:jpeg|png|jpg|webp)', text, re.IGNORECASE):
            chunk = text[max(0, m.start() - 400): m.start() + 50]
            for fid in re.findall(r'["\[]([a-zA-Z0-9_-]{28,50})["\],]', chunk):
                if fid not in seen:
                    seen.add(fid)
                    file_ids.append(fid)

        # Fallback: scan for explicit "id":"<ID>" patterns
        if not file_ids:
            for fid in re.findall(r'"id"\s*:\s*"([a-zA-Z0-9_-]{28,50})"', text):
                if fid not in seen:
                    seen.add(fid)
                    file_ids.append(fid)

        download_urls = [f"https://drive.google.com/uc?export=download&id={fid}"
                         for fid in file_ids[:max_imgs]]
        return [f"/api/proxy-image?url={requests.utils.quote(u, safe='')}"
                for u in download_urls]
    except Exception:
        return []


def is_sharepoint_url(url):
    return bool(url and "sharepoint.com" in url)

def fetch_fallback_images(name, brand_slug, ext_image_folder_url="", max_imgs=10, drive_service=None):
    """
    Full image fallback chain for centres with no brand CDN/sheet images:
    1. Google Drive folder link (ext_image_folder_url) — via API or HTML scrape
       SharePoint links are skipped (require Microsoft OAuth — not supported)
    2. Brand website scraper (x+why etc.)
    3. HubbleHQ
    """
    # 1. Drive folder link — skip SharePoint silently, it needs Microsoft OAuth
    if ext_image_folder_url and not is_sharepoint_url(ext_image_folder_url):
        if "drive.google.com" in ext_image_folder_url:
            imgs = fetch_drive_folder_images(ext_image_folder_url, max_imgs, drive_service=drive_service)
            if imgs:
                return imgs
    # 2. Brand website
    imgs = _fetch_brand_website_images(name, brand_slug, max_imgs)
    if imgs:
        return imgs
    # 3. HubbleHQ
    return fetch_hubble_images(name, brand_slug, max_imgs)

# ── Geocoding & Connectivity Enrichment ─────────────────────────────────────

_UK_POSTCODE_RE = re.compile(r'\b([A-Z]{1,2}[0-9][0-9A-Z]?\s*[0-9][A-Z]{2})\b', re.IGNORECASE)

_BRAND_STRIP_RE = re.compile(
    r'\b(flexible office space|serviced office|managed office|coworking|'
    r'workspace|work space|offices?|spaces?|centre|center|hub|house|'
    r'in chancery lane|near \w+|–[^,]+|—[^,]+|-[^,]+)\b',
    re.I
)
_WORKSPACE_BRANDS = re.compile(
    r'^(techspace|wework|regus|spaces|industrious|second home|'
    r'fora|uncommon|the office group|tog|clockwise|ix offices?|'
    r'landmark|orega|citibase|bizspace|bruntwood|'
    r'plexal|make|payload|runway east|white city place|'
    r'lab x|labx|bloom|\w+space)\s+',
    re.I
)


def _clean_address_for_geocoding(name, address):
    """Strip brand names and marketing text to get a plain street address."""
    addr = address.strip()
    # Remove brand prefix from address if it leaked in (e.g. "Techspace Scrutton Street")
    addr = _WORKSPACE_BRANDS.sub('', addr).strip()
    # Remove marketing suffixes like "- Flexible Office Space in Chancery Lane"
    addr = re.split(r'\s*[-–—]\s*(flexible|serviced|managed|cowork|office space)', addr, flags=re.I)[0].strip()
    addr = _BRAND_STRIP_RE.sub('', addr).strip(' ,')
    # Clean street name from the centre name if address is empty
    if not addr:
        addr = _WORKSPACE_BRANDS.sub('', name).strip()
        addr = _BRAND_STRIP_RE.sub('', addr).strip(' ,')
    return addr


def _address_looks_like_building(name, addr):
    """Return True if the address field is just the building/space name, not a real street address."""
    if not addr:
        return True
    a = addr.strip().lower()
    n = name.strip().lower()
    if a == n or a in n or n in a:
        return True
    has_street = bool(re.search(
        r'\b(street|st\b|road|rd\b|lane|ln\b|avenue|ave\b|place|square|'
        r'row|way|close|court|drive|gardens|hill|walk|wharf|yard|'
        r'[A-Z]{1,2}\d[\dA-Z]?\s*\d[A-Z]{2})\b', addr, re.I))
    return not has_street


_STREET_SUFFIX_RE = re.compile(
    r'\b(street|st|road|rd|lane|mews|avenue|ave|place|square|row|way|'
    r'close|court|drive|gardens|hill|walk|wharf|yard|alley|broadway|'
    r'crescent|grove|terrace|viaduct|passage|arcade|gate)\b', re.I
)


def geocode_address(name, address, brand=""):
    """Return (lat, lng, resolved_address).

    Priority order:
      1. Address from sheet  (postcode → Google Geocoding → Nominatim)
      2. Brand + building name search
      3. Building name only  (Google Places Text Search if key; Nominatim fallback)
    """
    gmaps_key = os.environ.get("GOOGLE_MAPS_API_KEY", "")
    nom_headers = {"User-Agent": "myHQ-onboarding-tool/1.0 (contact@myhq.in)"}
    clean_name = _WORKSPACE_BRANDS.sub('', name).strip()

    # If name itself looks like a street address (e.g. "12 David Mews") and
    # the sheet has no separate address field, treat the name as the address.
    name_is_street = bool(re.match(r'^\d+\b', name)) and bool(_STREET_SUFFIX_RE.search(name))
    effective_address = address.strip() or (name if name_is_street else "")

    def _nom(q):
        """Single Nominatim query → (lat, lng, hit_dict) or (None, None, None)."""
        try:
            r = requests.get(
                "https://nominatim.openstreetmap.org/search",
                params={"q": q, "format": "json", "limit": 1,
                        "countrycodes": "gb", "addressdetails": 1},
                headers=nom_headers, timeout=10
            )
            data = r.json()
            if data:
                h = data[0]
                return float(h["lat"]), float(h["lon"]), h
        except Exception:
            pass
        time.sleep(0.3)
        return None, None, None

    def _resolved(base_addr, hit):
        if base_addr:
            return base_addr
        ap = hit.get("address", {}) if hit else {}
        parts = [ap.get("house_number", ""), ap.get("road", ""),
                 ap.get("suburb", "") or ap.get("neighbourhood", ""),
                 ap.get("city", "") or ap.get("town", ""),
                 ap.get("postcode", "")]
        return ", ".join(p for p in parts if p).strip(", ")

    def _google_geocode(q):
        try:
            r = requests.get(
                "https://maps.googleapis.com/maps/api/geocode/json",
                params={"address": q, "key": gmaps_key, "region": "gb"}, timeout=10
            )
            data = r.json()
            if data.get("results"):
                loc = data["results"][0]["geometry"]["location"]
                resolved = data["results"][0].get("formatted_address", q)
                return float(loc["lat"]), float(loc["lng"]), resolved
        except Exception:
            pass
        return None, None, None

    # ── STEP 1: Address from sheet (or name-as-address) ───────────────────────
    if effective_address:
        # 1a. Postcode lookup
        m = _UK_POSTCODE_RE.search(effective_address)
        if m:
            postcode = m.group(1).replace(' ', '').upper()
            try:
                r = requests.get(f"https://api.postcodes.io/postcodes/{postcode}", timeout=8)
                if r.status_code == 200:
                    res = r.json().get("result", {})
                    if res.get("latitude") and res.get("longitude"):
                        return float(res["latitude"]), float(res["longitude"]), effective_address
            except Exception:
                pass

        # 1b. Google Geocoding
        if gmaps_key:
            lat, lng, resolved = _google_geocode(f"{effective_address}, London, UK")
            if lat:
                return lat, lng, resolved

        # 1c. Nominatim with address
        for q in [f"{effective_address}, London, UK", f"{effective_address}, UK"]:
            lat, lng, hit = _nom(q)
            if lat:
                return lat, lng, _resolved(effective_address, hit)

    # ── STEP 2: Brand + building name ─────────────────────────────────────────
    if brand:
        q = f"{brand} {name}, London, UK"
        if gmaps_key:
            lat, lng, resolved = _google_geocode(q)
            if lat:
                return lat, lng, resolved
        lat, lng, hit = _nom(q)
        if lat:
            return lat, lng, _resolved("", hit)

    # ── STEP 3: Building name only (London-verified) ──────────────────────────
    search_name = clean_name or name

    # 3a. Google Places Text Search (best for named buildings)
    if gmaps_key:
        try:
            r = requests.get(
                "https://maps.googleapis.com/maps/api/place/textsearch/json",
                params={"query": f"{search_name} London", "key": gmaps_key, "region": "gb"},
                timeout=10
            )
            data = r.json()
            if data.get("results"):
                res = data["results"][0]
                loc = res["geometry"]["location"]
                resolved = res.get("formatted_address", "")
                if any(kw in resolved for kw in ("London", "England", "UK")):
                    return float(loc["lat"]), float(loc["lng"]), resolved
        except Exception:
            pass
        lat, lng, resolved = _google_geocode(f"{search_name}, London, UK")
        if lat:
            return lat, lng, resolved

    # 3b. Nominatim building name — verify result is within Greater London
    for q in [f"{search_name}, London, UK", f"{name}, London, UK"]:
        lat, lng, hit = _nom(q)
        if lat and hit:
            ap = hit.get("address", {})
            city = (ap.get("city", "") or ap.get("town", "")).lower()
            county = ap.get("county", "").lower()
            state = ap.get("state", "").lower()
            if "london" in city or "london" in county or "london" in state:
                return lat, lng, _resolved("", hit)

    return None, None, address


def crop_to_3x2(img_bytes):
    """Centre-crop to 3:2 landscape (1200×800) and compress to under 3 MB."""
    if not PIL_AVAILABLE or not img_bytes:
        return img_bytes
    try:
        img = PILImage.open(io.BytesIO(img_bytes)).convert("RGB")
        w, h = img.size
        target_ratio = 3 / 2
        if w / h > target_ratio:
            new_w = int(h * target_ratio)
            left = (w - new_w) // 2
            img = img.crop((left, 0, left + new_w, h))
        elif w / h < target_ratio:
            new_h = int(w / target_ratio)
            top = (h - new_h) // 2
            img = img.crop((0, top, w, top + new_h))
        img = img.resize((1200, 800), PILImage.LANCZOS)
        target_size = 3 * 1024 * 1024
        quality = 88
        while quality >= 20:
            out = io.BytesIO()
            img.save(out, format="JPEG", quality=quality, optimize=True)
            if out.tell() <= target_size:
                break
            quality -= 5
        return out.getvalue()
    except Exception:
        return img_bytes

TFL_LINE_MAP = {
    "central": "CENTRAL", "northern": "NORTHERN", "jubilee": "JUBILEE",
    "victoria": "VICTORIA", "piccadilly": "PICCADILLY", "circle": "CIRCLE",
    "district": "DISTRICT", "bakerloo": "BAKERLOO", "metropolitan": "METROPOLITAN",
    "hammersmith-city": "HAMMERSMITH_AND_CITY", "elizabeth": "ELIZABETH",
    "london-overground": "LONDON_OVERGROUND", "overground": "LONDON_OVERGROUND",
    "dlr": "DLR", "national-rail": "NATIONAL_RAIL",
}
TFL_MODE_TYPE = {
    "tube": "METRO", "elizabeth-line": "METRO",
    "overground": "LOCAL", "dlr": "LOCAL", "national-rail": "LOCAL",
}

def get_tfl_connectivity(lat, lng):
    """Query TfL StopPoint API and return connectivity string like METRO:Old Street:NORTHERN:100."""
    try:
        r = requests.get(
            "https://api.tfl.gov.uk/StopPoint",
            params={
                "lat": lat, "lon": lng,
                "stopTypes": "NaptanMetroStation,NaptanRailStation",
                "radius": 1500, "returnLines": "true",
            },
            timeout=12
        )
        data = r.json()
    except Exception:
        return ""

    stops = data.get("stopPoints", [])
    seen = set()
    parts = []
    for stop in sorted(stops, key=lambda s: s.get("distance", 9999)):
        dist_raw = stop.get("distance", 0)
        dist = max(100, int(round(dist_raw / 100) * 100))
        raw_name = stop.get("commonName", "")
        station = re.sub(
            r'\s*(Underground Station|Rail Station|DLR Station|Overground Station|Station)\s*$',
            '', raw_name, flags=re.IGNORECASE
        ).strip()
        station = re.sub(r'\s*\(London\)\s*$', '', station).strip()
        # modes is a list of strings e.g. ["tube"]
        modes = stop.get("modes", [])
        lines_raw = [l.get("id", "").lower() for l in stop.get("lines", [])]

        for mode in modes:
            transport_type = TFL_MODE_TYPE.get(mode)
            if not transport_type:
                continue
            if mode == "national-rail":
                key = f"{station}|NATIONAL_RAIL"
                if key not in seen:
                    seen.add(key)
                    parts.append(f"LOCAL:{station}:NATIONAL_RAIL:{dist}")
            elif mode == "overground":
                key = f"{station}|LONDON_OVERGROUND"
                if key not in seen:
                    seen.add(key)
                    parts.append(f"LOCAL:{station}:LONDON_OVERGROUND:{dist}")
            elif mode == "dlr":
                key = f"{station}|DLR"
                if key not in seen:
                    seen.add(key)
                    parts.append(f"LOCAL:{station}:DLR:{dist}")
            else:
                for line_id in lines_raw:
                    line_name = TFL_LINE_MAP.get(line_id)
                    if not line_name:
                        continue
                    key = f"{station}|{line_name}"
                    if key not in seen:
                        seen.add(key)
                        parts.append(f"{transport_type}:{station}:{line_name}:{dist}")
        if len(parts) >= 6:
            break
    return ";".join(parts)

def fetch_about_text(name, address, provider_name="", provider_url="", brand_slug=""):
    """Try to find a description for a workspace by scraping its provider page or searching."""
    # workspace.co.uk: try scraping their building page directly
    is_workspace_brand = (brand_slug == "workspace" or
                          "workspace" in (provider_name or "").lower() or
                          "workspace.co.uk" in (provider_url or ""))
    if is_workspace_brand:
        slug = re.sub(r'[^a-z0-9]+', '-', name.lower()).strip('-')
        ws_url = f"https://www.workspace.co.uk/office-space/london/{slug}"
        try:
            r = requests.get(ws_url, headers={"User-Agent": "Mozilla/5.0"}, timeout=12)
            if r.status_code == 200:
                soup = BeautifulSoup(r.text, "lxml")
                for sel in [
                    "div.building-description", "div.about-building",
                    "section.description p", ".intro-text p",
                    "[class*='description'] p", "[class*='intro'] p",
                    ".building-intro", ".space-description",
                ]:
                    el = soup.select_one(sel)
                    if el:
                        txt = el.get_text(" ", strip=True)
                        if len(txt) > 80:
                            return txt
                # Fallback: first paragraph that mentions the building name
                for p in soup.find_all("p"):
                    txt = p.get_text(" ", strip=True)
                    if len(txt) > 100 and (name.split()[0].lower() in txt.lower() or "workspace" in txt.lower()):
                        return txt
        except Exception:
            pass

    # Try HubbleHQ — great source for London workspace descriptions
    try:
        slug = re.sub(r'[^a-z0-9]+', '-', name.lower()).strip('-')
        hubble_search = f"https://hubblehq.com/office-space/london/{slug}"
        rh = requests.get(hubble_search, headers={"User-Agent": "Mozilla/5.0"}, timeout=10)
        if rh.status_code == 200:
            soup_h = BeautifulSoup(rh.text, "lxml")
            # HubbleHQ description selectors
            for sel in [
                "[data-testid='building-description']", ".building-description",
                ".space-description", "[class*='description']", ".about-section p",
                "section[class*='about'] p", ".overview-text",
            ]:
                el = soup_h.select_one(sel)
                if el:
                    txt = el.get_text(" ", strip=True)
                    if len(txt) > 80:
                        return txt
            # Fallback: find the richest paragraph
            for p in soup_h.find_all("p"):
                txt = p.get_text(" ", strip=True)
                if len(txt) > 120 and (name.split()[0].lower() in txt.lower() or "office" in txt.lower()):
                    return txt
    except Exception:
        pass

    # Try HubbleHQ search
    try:
        rh2 = requests.get(
            "https://hubblehq.com/search",
            params={"query": f"{name} London", "type": "building"},
            headers={"User-Agent": "Mozilla/5.0"}, timeout=10
        )
        if rh2.status_code == 200:
            soup_h2 = BeautifulSoup(rh2.text, "lxml")
            # Find first result link matching the name
            first_name_lower = name.split()[0].lower()
            for a in soup_h2.find_all("a", href=True):
                if "/office-space/" in a["href"] and first_name_lower in a.get_text().lower():
                    full_url = "https://hubblehq.com" + a["href"] if a["href"].startswith("/") else a["href"]
                    rp = requests.get(full_url, headers={"User-Agent": "Mozilla/5.0"}, timeout=10)
                    if rp.status_code == 200:
                        sp = BeautifulSoup(rp.text, "lxml")
                        for p in sp.find_all("p"):
                            txt = p.get_text(" ", strip=True)
                            if len(txt) > 100:
                                return txt
                    break
    except Exception:
        pass

    # Try DuckDuckGo instant answer as fallback
    search_query = f'"{name}" London office space {address[:30]}'
    try:
        r = requests.get(
            "https://api.duckduckgo.com/",
            params={"q": search_query, "format": "json", "no_redirect": 1, "no_html": 1},
            headers={"User-Agent": "Mozilla/5.0"}, timeout=8
        )
        data = r.json()
        abstract = data.get("AbstractText", "").strip()
        if abstract and len(abstract) > 80:
            return abstract
    except Exception:
        pass

    return ""


_BRAND_DESCRIPTIONS = {
    "x-why": "x+why is a community-focused flexible workspace provider known for its design-led, sustainable offices and curated member events.",
    "regus": "Regus is one of the world's largest providers of flexible workspaces, offering fully equipped offices, coworking and meeting rooms in prime locations.",
    "spaces": "Spaces is a creative coworking brand offering inspiring, design-forward work environments designed to foster collaboration and community.",
    "wework": "WeWork provides flexible workspaces designed for productivity, with modern amenities, community programming and prime city-centre locations.",
    "hq": "HQ is a flexible workspace brand delivering professional office environments with a focus on value, convenience and service.",
    "signature": "Signature is a premium serviced office brand offering sophisticated, fully-managed workspaces in prestigious London addresses.",
    "workspace": "Workspace Group is a leading provider of flexible office space across London, offering vibrant communities for growing businesses.",
    "clubhouse": "Clubhouse offers high-spec private offices and coworking lounges in London's most sought-after neighbourhoods.",
    "homework": "HomeWork provides boutique, design-led flexible offices built around community and wellbeing in London's residential neighbourhoods.",
}

_LINE_DISPLAY = {
    "CENTRAL": "Central line", "NORTHERN": "Northern line", "JUBILEE": "Jubilee line",
    "VICTORIA": "Victoria line", "PICCADILLY": "Piccadilly line", "CIRCLE": "Circle line",
    "DISTRICT": "District line", "BAKERLOO": "Bakerloo line",
    "METROPOLITAN": "Metropolitan line", "HAMMERSMITH_AND_CITY": "Hammersmith & City line",
    "ELIZABETH": "Elizabeth line", "LONDON_OVERGROUND": "London Overground",
    "DLR": "DLR", "NATIONAL_RAIL": "National Rail",
}

def _parse_connectivity_readable(connectivity):
    """
    Convert raw connectivity string (e.g. 'METRO:Old Street:NORTHERN:100;LOCAL:Shoreditch:LONDON_OVERGROUND:300')
    into a list of human-readable labels like ['Old Street (Northern line)', 'Shoreditch (Overground)'].
    """
    if not connectivity:
        return []
    labels = []
    for part in connectivity.split(";"):
        part = part.strip()
        segments = part.split(":")
        if len(segments) >= 3:
            station = segments[1].strip()
            line_slug = segments[2].strip()
            line_display = _LINE_DISPLAY.get(line_slug, line_slug.replace("_", " ").title())
            labels.append(f"{station} ({line_display})")
        elif part:
            # Fallback: just take the raw part if it doesn't look like a slug
            if not re.match(r'^[A-Z_]+$', part):
                labels.append(part)
    return labels


def generate_about_text(name, address, brand_slug="", connectivity="", price=0, amenities=None):
    """
    Synthesise a professional about-the-space blurb from known centre data.
    Used as a final fallback when no scraped description is available.
    """
    # Extract neighbourhood from address
    parts = [p.strip() for p in address.split(",") if p.strip()]
    neighbourhood = parts[-2] if len(parts) >= 2 else (parts[0] if parts else "London")
    neighbourhood = re.sub(r'\b[A-Z]{1,2}\d[\dA-Z]?\s*\d[A-Z]{2}\b', '', neighbourhood, flags=re.IGNORECASE).strip().strip(",").strip()
    if not neighbourhood:
        neighbourhood = "London"

    brand_blurb = _BRAND_DESCRIPTIONS.get(brand_slug.lower().replace("+", "-").replace(" ", "-"), "")

    # Transport sentence — parse connectivity into readable station names
    transport = ""
    stations = _parse_connectivity_readable(connectivity)[:2]
    if stations:
        transport = f" Conveniently located a short walk from {' and '.join(stations)}."

    # Price sentence
    price_line = f" Private offices available from £{price:,}/desk/month." if price else ""

    # Amenities sentence
    amenity_labels = {
        "lan": "high-speed internet", "charging": "charging stations",
        "meeting_rooms": "meeting rooms", "phone_booths": "phone booths",
        "printing": "printing facilities", "cafe": "an on-site café",
        "reception": "reception services", "parking": "parking",
        "bike_storage": "bike storage", "showers": "shower facilities",
        "gym": "a gym", "rooftop": "a rooftop terrace",
    }
    listed = [amenity_labels[a] for a in (amenities or []) if a in amenity_labels]
    amenity_line = f" The space is equipped with {', '.join(listed[:4])}." if listed else ""

    if brand_blurb:
        # Extract the operator description cleanly
        try:
            operator = brand_blurb[brand_blurb.index(' is ') + 4 : brand_blurb.index('.')].strip()
        except ValueError:
            operator = "a leading flexible workspace provider"
        return (f"{name} is a flexible workspace in {neighbourhood}, operated by {operator}."
                f"{transport}{price_line}{amenity_line}"
                f" A professional environment designed to help teams focus, collaborate and grow.")
    else:
        return (f"{name} is a premium flexible workspace located in {neighbourhood}."
                f"{transport}{price_line}{amenity_line}"
                f" A fully-serviced environment designed to help businesses of all sizes thrive.")


# ── Data parsing ─────────────────────────────────────────────────────────────
def detect_url_type(url):
    """Returns 'google_sheet', 'sharepoint', 'onedrive', 'dropbox', or 'other'."""
    lower = url.lower()
    if 'docs.google.com/spreadsheets' in lower:
        return 'google_sheet'
    if 'sharepoint.com' in lower or '1drv.ms' in lower or 'onedrive.live.com' in lower:
        return 'sharepoint'
    if 'dropbox.com' in lower:
        return 'dropbox'
    return 'other'

def extract_sheet_id(url):
    m = re.search(r'/spreadsheets/d/([a-zA-Z0-9_-]+)', url)
    return m.group(1) if m else None

def parse_google_sheet(url):
    """Returns (xlsx_bytes, None) or (None, error_string)."""
    sheet_id = extract_sheet_id(url)
    if not sheet_id:
        return None, "Could not extract sheet ID from URL"
    gid_match = re.search(r'gid=(\d+)', url)
    gid = gid_match.group(1) if gid_match else None
    base_xlsx = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
    xlsx_urls = ([f"{base_xlsx}&gid={gid}", base_xlsx] if gid else [base_xlsx])
    req_headers = {"User-Agent": "Mozilla/5.0"}
    for xlsx_url in xlsx_urls:
        try:
            r = requests.get(xlsx_url, timeout=25, headers=req_headers)
            if r.status_code == 403:
                return None, "Sheet is private — please make it publicly accessible (Share → Anyone with the link → Viewer)"
            if r.status_code == 200 and r.content[:4] == b'PK\x03\x04':
                return r.content, None  # Return XLSX bytes
        except Exception as e:
            return None, str(e)
    return None, "Could not fetch sheet data"

def fetch_sharepoint_excel(url, auth=None):
    """Try to download an Excel file from a SharePoint sharing link."""
    headers = {"User-Agent": "Mozilla/5.0"}
    req_auth = (auth["username"], auth.get("password", "")) if auth and auth.get("username") else None
    # Convert sharing URL to download URL
    # Pattern: https://xxx.sharepoint.com/:x:/s/SITE/FILE_ID?...
    # Download: append ?download=1 or use /download suffix
    download_url = url.split('?')[0]
    if '/:x:/' in download_url or '/:xl:/' in download_url:
        download_url = re.sub(r'/:(x|xl|xlsx):', '/:', download_url)

    # Try direct download with ?download=1
    for attempt_url in [url.split('?')[0] + '?download=1', url + '&download=1', url]:
        try:
            r = requests.get(attempt_url, timeout=25, headers=headers, auth=req_auth, allow_redirects=True)
            if r.status_code == 401:
                return None, "__needs_auth__"
            if r.status_code == 200:
                content_type = r.headers.get('content-type', '').lower()
                content_disp = r.headers.get('content-disposition', '').lower()
                if ('spreadsheet' in content_type or 'excel' in content_type or
                    'xlsx' in content_type or 'xlsx' in content_disp or
                    r.content[:4] == b'PK\x03\x04'):  # ZIP/XLSX magic bytes
                    return r.content, None
        except Exception:
            pass

    return None, (
        "Could not download the SharePoint file automatically. "
        "Please download it manually: open the link in your browser, "
        "then download the Excel file and upload it using the 'Upload Excel / CSV' tab."
    )

def fetch_dropbox_file(url):
    """Convert Dropbox share link to direct download."""
    dl_url = url.replace('www.dropbox.com', 'dl.dropboxusercontent.com').replace('?dl=0', '').replace('?dl=1', '')
    try:
        r = requests.get(dl_url, timeout=25, headers={"User-Agent": "Mozilla/5.0"})
        if r.status_code == 200 and r.content[:4] == b'PK\x03\x04':
            return r.content, None
    except Exception as e:
        return None, str(e)
    return None, "Could not download from Dropbox. Make sure the link is set to 'Anyone with the link can view'."

IWG_SLUGS = {"regus", "spaces", "signature", "clubhouse", "homework", "hq"}
LONDON_POSTCODE_RE = re.compile(r'\b(E|EC|N|NW|SE|SW|W|WC)\d+\w*\b', re.I)

def _find_header_row(rows, required_cols):
    """Find the index of the row that contains all required column names."""
    for i, row in enumerate(rows[:10]):
        vals = {str(c).strip() for c in row if c}
        if all(col in vals for col in required_cols):
            return i
    return None

_SQFT_PER_DESK = 75  # standard London flexible office density estimate

def _parse_workspace_crm(all_rows, header_idx, provider_name, override_brand_slug, openpyxl_mode=False):
    """Parse Workspace CRM (Dynamics 365) availability export.
    Columns: Property | Address 1 (Property) | Address 2 (Property) |
             Postal Code (Property) | Sq. Ft. | ASK NetRSC PCM | Image URL Web | ...
    No explicit desk count — estimated from Sq. Ft. at 75 sq ft/desk.
    """
    if openpyxl_mode:
        headers = [str(c.value).strip() if c.value else "" for c in all_rows[header_idx]]
        def gv(row, idx):
            if idx is None or idx >= len(row):
                return ""
            v = row[idx].value if hasattr(row[idx], "value") else row[idx]
            return str(v).strip() if v is not None else ""
    else:
        headers = [str(c).strip() if c else "" for c in all_rows[header_idx]]
        def gv(row, idx):
            if idx is None or idx >= len(row):
                return ""
            return str(row[idx]).strip() if row[idx] else ""

    hl = [h.lower() for h in headers]
    def col(name):
        name_l = name.lower()
        for i, h in enumerate(hl):
            if h == name_l:
                return i
        return None

    prop_col = col("property")
    addr1_col = col("address 1 (property) (property)") or col("address 1 (property)")
    addr2_col = col("address 2 (property) (property)") or col("address 2 (property)")
    pc_col   = col("postal code (property) (property)") or col("postal code (property)")
    sqft_col = col("sq. ft.")
    pcm_col  = col("ask netrsc pcm") or col("ask netrsc pcm")
    img_col  = col("image url web")

    if prop_col is None or pcm_col is None:
        return [], "Could not find Property or ASK NetRSC PCM columns"

    buildings = {}
    for row in all_rows[header_idx + 1:]:
        prop = gv(row, prop_col)
        if not prop:
            continue
        addr = ", ".join(p for p in [gv(row, addr1_col), gv(row, addr2_col), gv(row, pc_col)] if p)
        if addr and not LONDON_POSTCODE_RE.search(addr):
            continue

        pcm_raw = re.sub(r'[^\d.]', '', gv(row, pcm_col).replace('£', '').replace(',', ''))
        try:
            pcm = float(pcm_raw) if pcm_raw else 0.0
        except ValueError:
            pcm = 0.0

        sqft_raw = re.sub(r'[^\d]', '', gv(row, sqft_col))
        try:
            sqft = int(sqft_raw) if sqft_raw else 0
        except ValueError:
            sqft = 0

        estimated_desks = max(round(sqft / _SQFT_PER_DESK), 1) if sqft > 0 else 1
        per_desk = pcm / estimated_desks if pcm > 0 else 0.0

        img_url = ""
        if img_col is not None:
            candidate = gv(row, img_col)
            if candidate and candidate.startswith("http") and not _is_floorplan_url(candidate):
                img_url = candidate

        if prop not in buildings:
            buildings[prop] = {"name": prop, "address": addr, "per_desk_prices": [], "image_urls": []}
        if 50 < per_desk < 10000:
            buildings[prop]["per_desk_prices"].append(per_desk)
        if img_url and img_url not in buildings[prop]["image_urls"]:
            buildings[prop]["image_urls"].append(img_url)

    brand_slug = override_brand_slug or "workspace"
    building_name = provider_name or "Workspace"
    centres = []
    for i, b in enumerate(buildings.values()):
        min_price = int(min(b["per_desk_prices"])) if b["per_desk_prices"] else 0
        display_name = re.sub(r'^[A-Z]{1,3}\s*[-–]\s*', '', b["name"]).strip()
        centres.append({
            "id": i + 1,
            "name": building_name,
            "address": b["address"],
            "building_name": display_name,
            "brand_slug": brand_slug,
            "city_slug": "london",
            "lat": None, "lng": None,
            "about": "",
            "price": min_price,
            "amenities": ["wifi", "power-backup", "lan", "charging", "breakout-recreational-area", "conference-room"],
            "connectivity": "",
            "ext_image_folder_url": "",
            "cdn_ref": None,
            "image_urls": b.get("image_urls", []),
            "drive_folder_id": None,
            "drive_folder_url": None,
            "super_area": "",
            "total_seatings": "",
        })
    return centres, None

def parse_csv_to_centres(csv_text, provider_name="provider", override_brand_slug=""):
    import csv, io as _io
    reader = csv.reader(_io.StringIO(csv_text))
    all_rows = list(reader)
    if not all_rows:
        return [], "CSV has no data rows"

    # ── Workspace CRM (Dynamics 365) format detection ─────────────────────
    crm_header_idx = _find_header_row(all_rows, {"Property", "ASK NetRSC PCM"})
    if crm_header_idx is None:
        crm_header_idx = _find_header_row(all_rows, {"Property", "Ask NetRSC PCM"})
    if crm_header_idx is not None:
        return _parse_workspace_crm(all_rows, crm_header_idx, provider_name, override_brand_slug)

    # ── Workspace.co.uk format detection ──────────────────────────────────
    # "Address" column may be absent in partner sheets — match on other key columns
    ws_header_idx = _find_header_row(all_rows, {"Building", "Address", "Sq. Ft.", "Desks From"})
    if ws_header_idx is None:
        ws_header_idx = _find_header_row(all_rows, {"Building", "Sq. Ft.", "Desks From", "Report pricing"})
    if ws_header_idx is not None:
        return _parse_workspace_uk(all_rows, ws_header_idx, provider_name, override_brand_slug)

    # ── Generic / Regus format ─────────────────────────────────────────────
    # Find header row
    header_idx = _find_header_row(all_rows, {"centre_name"}) or \
                 _find_header_row(all_rows, {"Building"}) or \
                 _find_header_row(all_rows, {"Name"}) or 0
    headers = [str(c).strip() if c else f"col{i}" for i, c in enumerate(all_rows[header_idx])]
    reader2 = csv.DictReader(_io.StringIO("\n".join(
        ",".join(f'"{str(c) if c else ""}"' for c in row)
        for row in all_rows[header_idx:]
    )))
    rows = list(reader2)
    if not rows:
        return [], "CSV has no data rows after header"

    def _parse_desk_range(s):
        """Parse '30-40' → 35 (average), '30' → 30. Returns average of range or single value."""
        if not s:
            return None
        s = str(s).strip()
        m = re.search(r'(\d+)\s*[-–]\s*(\d+)', s)
        if m:
            return (float(m.group(1)) + float(m.group(2))) / 2
        m = re.search(r'(\d+)', s)
        if m:
            return float(m.group(1))
        return None

    centres = []
    seen_names = {}  # name → index in centres list, for deduplication
    is_iwg = override_brand_slug in IWG_SLUGS or override_brand_slug == ""
    for i, row in enumerate(rows):
        keys_lower = {(k.lower().strip() if k else ""): v for k, v in row.items()}
        name_raw = (keys_lower.get("centre_name") or keys_lower.get("building") or
                    keys_lower.get("name") or keys_lower.get("centre name") or "").strip()
        # Strip "Virtual Tour" hyperlink text embedded in building name cells
        name = re.split(r'\n|\\n', name_raw)[0].strip()
        name = re.sub(r'\s*virtual\s*tour\s*$', '', name, flags=re.IGNORECASE).strip()
        if not name:
            continue
        address = (keys_lower.get("street_address") or keys_lower.get("address") or "").strip()
        lat_raw = keys_lower.get("latitude") or keys_lower.get("lat") or ""
        lng_raw = keys_lower.get("longitude") or keys_lower.get("lng") or ""
        price_raw = keys_lower.get("min_cost") or keys_lower.get("report pricing") or keys_lower.get("price") or "0"
        about = (keys_lower.get("about") or keys_lower.get("description") or "").strip()

        # Desk count: support "30-40" range → average
        desks_raw = (keys_lower.get("desks from") or keys_lower.get("desks") or
                     keys_lower.get("number of desks") or keys_lower.get("desk count") or "")
        avg_desks = _parse_desk_range(desks_raw)

        try:
            lat = float(lat_raw) if lat_raw else None
            lng = float(lng_raw) if lng_raw else None
        except ValueError:
            lat = lng = None

        total_price = _parse_price(price_raw)
        # If price looks like a total (not per-desk) and desk count is available, compute per-desk
        if total_price and avg_desks and avg_desks > 1:
            price = round(total_price / avg_desks)
        else:
            price = total_price
        # Sanity filter: per-desk monthly price below £50 is implausible in London — treat as 0
        if price and price < 50:
            price = 0

        amenities = _extract_regus_amenities(keys_lower)

        if is_iwg:
            building_name, brand_slug = detect_brand(name)
        else:
            brand_slug = override_brand_slug
            building_name = provider_name

        cdn_ref = get_cdn_ref(name) if is_iwg else None

        # Extract space image URLs — skip floorplan columns and floorplan URLs
        sheet_image_urls = []
        for k, v in keys_lower.items():
            if not k:
                continue
            if _is_floorplan_url(k):
                continue
            if any(kw in k for kw in ("image", "photo", "picture", "img")):
                v_str = str(v).strip() if v else ""
                if v_str.startswith("http") and not _is_floorplan_url(v_str) and v_str not in sheet_image_urls:
                    sheet_image_urls.append(v_str)

        # Deduplicate by name — keep first valid price; only update if new price is
        # plausible (>= £50/desk) AND lower than the current price (better "from" price)
        name_key = name.lower()
        if name_key in seen_names:
            existing = centres[seen_names[name_key]]
            if price and price >= 50 and (not existing["price"] or price < existing["price"]):
                existing["price"] = price
            continue

        seen_names[name_key] = len(centres)
        centres.append({
            "id": i + 1,
            "name": name,
            "address": address,
            "building_name": building_name,
            "brand_slug": brand_slug,
            "city_slug": "london",
            "lat": lat,
            "lng": lng,
            "about": about,
            "price": price,
            "amenities": amenities,
            "connectivity": "",
            "ext_image_folder_url": "",
            "cdn_ref": cdn_ref,
            "image_urls": sheet_image_urls,
            "drive_folder_id": None,
            "drive_folder_url": None,
            "super_area": keys_lower.get("sq. ft.", "") or "",
            "total_seatings": desks_raw or keys_lower.get("desks from", "") or "",
        })
    return centres, None

def _parse_workspace_uk(all_rows, header_idx, provider_name, override_brand_slug):
    """Parse Workspace.co.uk availability sheet format."""
    headers = [str(c).strip() if c else "" for c in all_rows[header_idx]]

    def col(name):
        try:
            return headers.index(name)
        except ValueError:
            return None

    bldg_col = col("Building")
    addr_col = col("Address")
    sqft_col = col("Sq. Ft.")
    desks_col = col("Desks From")
    price_col = col("Report pricing")
    img_col = col("Unit Image")

    if bldg_col is None:
        return [], "Could not find 'Building' column in Workspace.co.uk sheet"

    buildings = {}
    for row in all_rows[header_idx + 1:]:
        if len(row) <= max(filter(lambda x: x is not None, [bldg_col, addr_col or 0, price_col or 0])):
            continue
        bldg_raw = row[bldg_col].strip() if bldg_col < len(row) else ""
        # Strip "Virtual Tour" hyperlink text sometimes embedded in building name cells
        bldg = re.split(r'\n|\\n', bldg_raw)[0].strip()
        bldg = re.sub(r'\s*virtual\s*tour\s*$', '', bldg, flags=re.IGNORECASE).strip()
        addr = row[addr_col].strip() if addr_col is not None and addr_col < len(row) else ""
        if not bldg:
            continue
        # Filter to London postcodes only
        if addr and not LONDON_POSTCODE_RE.search(addr):
            continue
        # Clean price
        price_raw = row[price_col].strip() if price_col is not None and price_col < len(row) else ""
        price_raw = re.sub(r'[^\d.]', '', price_raw.replace('Â£','').replace('£','').replace(',',''))
        price = int(float(price_raw)) if price_raw and float(price_raw) > 0 else 0

        sqft_raw = row[sqft_col].strip() if sqft_col is not None and sqft_col < len(row) else ""
        sqft = int(re.sub(r'[^\d]', '', sqft_raw)) if sqft_raw and re.search(r'\d', sqft_raw) else 0

        desks_raw = row[desks_col].strip() if desks_col is not None and desks_col < len(row) else ""
        _dm = re.search(r'(\d+)\s*[-–]\s*(\d+)', desks_raw)
        if _dm:
            desks = round((int(_dm.group(1)) + int(_dm.group(2))) / 2)
        elif desks_raw and re.search(r'\d', desks_raw):
            desks = int(re.sub(r'[^\d]', '', desks_raw.split('-')[0].split('–')[0]))
        else:
            desks = 0

        # Extract image URL from Unit Image column (never floorplans)
        img_url = ""
        if img_col is not None and img_col < len(row):
            candidate = row[img_col].strip()
            if candidate and candidate.startswith("http") and not _is_floorplan_url(candidate):
                img_url = candidate

        key = bldg
        if key not in buildings:
            buildings[key] = {"name": bldg, "address": addr, "sqft": 0, "desks": 0, "options": [], "image_urls": []}
        buildings[key]["sqft"] += sqft
        buildings[key]["desks"] += desks
        # Only store option when desk count is known — dividing by 0 or 1 default
        # gives total price, not per-desk price, which would be wrong.
        if price > 0 and desks > 0:
            buildings[key]["options"].append((price, desks))
        if img_url and img_url not in buildings[key]["image_urls"]:
            buildings[key]["image_urls"].append(img_url)

    brand_slug = override_brand_slug or "workspace"
    building_name = provider_name or "Workspace"

    centres = []
    for i, b in enumerate(buildings.values()):
        # Derive per-desk price: lowest total option / its desk count
        per_desk_prices = [p / d for p, d in b["options"] if p > 0 and d >= 1 and 50 < p / d < 10000]
        min_price = int(min(per_desk_prices)) if per_desk_prices else 0
        # Strip internal building code prefix like "BK - " or "CE - "
        display_name = re.sub(r'^[A-Z]{1,3}\s*[-–]\s*', '', b["name"]).strip()
        centres.append({
            "id": i + 1,
            "name": building_name,
            "address": b["address"],
            "building_name": display_name,
            "brand_slug": brand_slug,
            "city_slug": "london",
            "lat": None,
            "lng": None,
            "about": "",
            "price": min_price,
            "amenities": ["wifi", "power-backup", "lan", "charging", "breakout-recreational-area", "conference-room"],
            "connectivity": "",
            "ext_image_folder_url": "",
            "cdn_ref": None,
            "image_urls": b.get("image_urls", []),
            "drive_folder_id": None,
            "drive_folder_url": None,
            "super_area": b["sqft"] if b["sqft"] else "",
            "total_seatings": b["desks"] if b["desks"] else "",
        })
    return centres, None

def _extract_regus_amenities(row_keys):
    slugs = {"wifi", "power-backup", "lan", "charging"}
    for key, val in row_keys.items():
        if not key:
            continue
        val_str = str(val).strip().lower()
        if val_str not in ("true", "1", "yes", "y", "x", "✓", "✔"):
            continue
        detected = detect_amenities_from_text(key)
        slugs.update(detected)
    # Return in APPROVED_AMENITIES order, child slugs only
    return [slug for slug, _ in APPROVED_AMENITIES if slug in slugs]

def _cell_url(cell):
    """Extract URL from a cell — checks hyperlink then value."""
    if cell.hyperlink and cell.hyperlink.target:
        t = cell.hyperlink.target
        if t.startswith("http"):
            return t
    v = str(cell.value or "").strip()
    return v if v.startswith("http") else ""

def _parse_xwhy_xlsx(xlsx_bytes, provider_name, brand_slug):
    """
    Parser for x+why's custom availability format.
    - Site Addresses tab: master list of centres
    - Regional tabs: pricing (min Cost PCM) + photo folder links ("Photo's here" hyperlinks)
    Uses max_row cap on iter_rows to avoid hanging on ghost-row sheets.
    """
    from openpyxl import load_workbook
    # Load WITHOUT read_only so hyperlinks are accessible; cap rows at iter time
    wb = load_workbook(io.BytesIO(xlsx_bytes), data_only=True)

    # 1. Build address list from Site Addresses tab
    site_tab = next((s for s in wb.sheetnames if "site address" in s.lower()), None)
    if not site_tab:
        return None, "No 'Site Addresses' tab found"

    sites = []
    header_found = False
    for row in wb[site_tab].iter_rows(min_row=1, max_row=200, values_only=True):
        vals = [str(v).strip() if v else "" for v in row]
        if not any(vals):
            continue
        if not header_found:
            if any("site name" in v.lower() or "street" in v.lower() for v in vals):
                header_found = True
            continue
        name = vals[1] if len(vals) > 1 else ""
        street = vals[2] if len(vals) > 2 else ""
        city = vals[3] if len(vals) > 3 else ""
        postcode = vals[4] if len(vals) > 4 else ""
        if name:
            sites.append({"name": name,
                          "address": f"{street}, {city} {postcode}".strip(", "),
                          "postcode": postcode})

    if not sites:
        return None, "No centres found in Site Addresses tab"

    # 2. Scan regional tabs for pricing AND photo folder links, keyed by postcode
    SKIP_TABS = {"site addresses", "ascot incentive"}
    PC_RE = re.compile(r'\b([A-Z]{1,2}\d[\dA-Z]?\s*\d[A-Z]{2})\b')
    price_map = {}   # normalised_postcode -> min price per desk per month
    photo_map = {}   # normalised_postcode -> folder URL

    # Keywords that identify the per-desk price column header
    _PER_DESK_KW = ("desk rate", "price per desk", "per desk", "desk price")
    # Keywords that identify a total room/office cost column (used as fallback)
    _TOTAL_KW = ("cost pcm", "list price", "total pcm", "monthly cost", "total cost", "office cost", "price pcm")
    # Keywords that identify a desk / seat count column (used for fallback division)
    _DESK_COUNT_KW = ("no. of desk", "number of desk", "desk count", "seats", "capacity", "no of desk", "num desk", "desks")

    def _find_col_by_kw(ws, keywords):
        """Scan first 10 rows; return the index of the first column whose header contains any keyword."""
        for row in ws.iter_rows(min_row=1, max_row=10, values_only=True):
            vals = [str(v).strip().lower() if v else "" for v in row]
            for i, v in enumerate(vals):
                if any(kw in v for kw in keywords):
                    return i
        return None

    def _cell_float(cell):
        """Extract a float from a cell value, stripping currency symbols."""
        if cell is None:
            return None
        try:
            return float(str(cell.value).replace(',', '').replace('£', '').strip())
        except Exception:
            return None

    def _per_desk_from_option(total, desks):
        """Return per-desk price given a total office cost and desk count. Returns None if invalid."""
        if total and total > 0 and desks and desks >= 1 and total < 500_000:
            per_desk = total / desks
            if 50 < per_desk < 10000:
                return per_desk
        return None

    for sheet_name in wb.sheetnames:
        if sheet_name.lower() in SKIP_TABS:
            continue
        ws = wb[sheet_name]
        per_desk_col = _find_col_by_kw(ws, _PER_DESK_KW)
        total_col = None if per_desk_col is not None else _find_col_by_kw(ws, _TOTAL_KW)
        desk_count_col = None if per_desk_col is not None else _find_col_by_kw(ws, _DESK_COUNT_KW)
        current_pc = None
        prices = []      # per-desk prices for current centre
        options = []     # (total, desks) tuples for fallback

        for row in ws.iter_rows(min_row=1, max_row=300):  # cap — real data is <50 rows
            col1_cell = row[1] if len(row) > 1 else None
            col1 = str(col1_cell.value).strip() if col1_cell and col1_cell.value else ""
            if not col1:
                continue

            pc_match = PC_RE.search(col1)
            if pc_match:
                # Save previous centre prices
                if current_pc:
                    if not prices and options:
                        # Fallback: lowest-total option divided by its desk count
                        options.sort(key=lambda x: x[0])
                        for total, desks in options:
                            pd = _per_desk_from_option(total, desks)
                            if pd:
                                prices.append(pd)
                                break
                    if prices:
                        existing = price_map.get(current_pc)
                        price_map[current_pc] = min(prices) if not existing else min(existing, min(prices))
                current_pc = re.sub(r'\s+', '', pc_match.group(1)).upper()
                prices = []
                options = []

            elif current_pc and "photo" in col1.lower():
                # Extract the hyperlink from this cell
                link = None
                if col1_cell.hyperlink and col1_cell.hyperlink.target:
                    link = col1_cell.hyperlink.target
                elif col1.startswith("http"):
                    link = col1
                if link and link.startswith("http") and current_pc not in photo_map:
                    photo_map[current_pc] = normalize_drive_folder_url(link)

            elif current_pc:
                if per_desk_col is not None:
                    # Read from the per-desk price column directly
                    try:
                        cost_cell = row[per_desk_col] if len(row) > per_desk_col else None
                        cost = cost_cell.value if cost_cell else None
                        if cost is not None:
                            val = float(str(cost).replace(',', '').replace('£', '').strip())
                            if 50 < val < 10000:
                                prices.append(val)
                    except Exception:
                        pass
                elif total_col is not None:
                    # Fallback: collect (total, desks) per option to derive per-desk later
                    try:
                        total_cell = row[total_col] if len(row) > total_col else None
                        total_val = _cell_float(total_cell)
                        desks_val = 1
                        if desk_count_col is not None and len(row) > desk_count_col:
                            d = _cell_float(row[desk_count_col])
                            if d and d >= 1:
                                desks_val = int(d)
                        if total_val and total_val > 0:
                            options.append((total_val, desks_val))
                    except Exception:
                        pass

        if current_pc:
            if not prices and options:
                options.sort(key=lambda x: x[0])
                for total, desks in options:
                    pd = _per_desk_from_option(total, desks)
                    if pd:
                        prices.append(pd)
                        break
            if prices:
                existing = price_map.get(current_pc)
                price_map[current_pc] = min(prices) if not existing else min(existing, min(prices))

    # 3. Build centre list matched by postcode
    centres = []
    for i, site in enumerate(sites):
        pc_key = re.sub(r'\s+', '', site["postcode"]).upper()
        price = price_map.get(pc_key, 0)
        photo_url = photo_map.get(pc_key, "")
        centres.append({
            "id": i + 1,
            "name": site["name"],
            "address": site["address"],
            "building_name": provider_name,
            "brand_slug": brand_slug or "x-why",
            "city_slug": "london",
            "lat": None, "lng": None,
            "about": "",
            "price": int(price) if price else 0,
            "amenities": ["wifi", "power-backup", "lan", "charging"],
            "connectivity": "",
            "ext_image_folder_url": photo_url,
            "cdn_ref": None,
            "image_urls": [],
            "drive_folder_id": None,
            "drive_folder_url": None,
        })
    return centres, None


def _detect_labs_broker_sheet(ws):
    """Return (header_row_idx, building_col, desk_rate_col) if this looks like a LABS broker sheet, else None."""
    rows = list(ws.iter_rows(min_row=1, max_row=15, values_only=True))
    for ri, row in enumerate(rows):
        vals = [str(v).strip().lower() if v is not None else "" for v in row]
        if "building" in vals and "desk rate" in vals:
            return ri, vals.index("building"), vals.index("desk rate")
    return None


def _parse_labs_broker_xlsx(xlsx_bytes, provider_name, override_brand_slug):
    """
    Parser for LABS broker/agent availability sheets.
    Format: Building | Office No. | Desks | INT/EXT | SQFT | List Price | Desk Rate | Month Available | Notes
    Groups rows by Building across all sheets, picks the minimum Desk Rate per building.
    """
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(xlsx_bytes), data_only=True)

    # building_name -> list of desk rates
    building_rates = {}
    # preserve insertion order (first seen = first in output)
    building_order = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        result = _detect_labs_broker_sheet(ws)
        if result is None:
            continue
        header_idx, building_col, desk_rate_col = result
        rows = list(ws.iter_rows(min_row=header_idx + 2, values_only=True))
        for row in rows:
            if not row or all(v is None for v in row):
                continue
            building = row[building_col] if building_col < len(row) else None
            if not building or str(building).strip() == "":
                continue
            building = str(building).strip()
            rate = row[desk_rate_col] if desk_rate_col < len(row) else None
            if isinstance(rate, str):
                rate = re.sub(r"[£,\s]", "", rate)
                try:
                    rate = float(rate)
                except ValueError:
                    rate = None
            if building not in building_rates:
                building_rates[building] = []
                building_order.append(building)
            if isinstance(rate, (int, float)) and rate > 0:
                building_rates[building].append(rate)

    if not building_order:
        return [], "No building data found in LABS broker sheet"

    # Known addresses for LABS centres
    _LABS_ADDRESSES = {
        "90 High Holborn":   "90 High Holborn, London, WC1V 6LJ",
        "Hogarth House":     "33-35 Bow Street, London, WC2E 7AU",
        "LABS House":        "15-19 Bloomsbury Way, London, WC1A 2TH",
        "Southampton Place": "14-15 Southampton Place, London, WC1A 2AJ",
        "Atrium":            "1 Juniper Drive, Hawley Wharf, London, NW1 8NZ",
        "Dockray Place":     "Dockray Place, Hawley Wharf, London, NW1 8NZ",
        "Hawley Lock":       "Hawley Wharf, London, NW1 8NZ",
        "Lockside":          "Lockside, Hawley Wharf, London, NW1 8NZ",
        "Triangle":          "Triangle, Hawley Wharf, London, NW1 8NZ",
    }

    centres = []
    for i, building in enumerate(building_order, 1):
        rates = building_rates[building]
        min_rate = int(min(rates)) if rates else 0
        brand_slug = override_brand_slug or "labs"
        address = _LABS_ADDRESSES.get(building, f"{building}, London")
        lat, lng, resolved_address = geocode_address(building, address, brand=brand_slug)
        centres.append({
            "id": i,
            "name": building,
            "address": resolved_address or address,
            "building_name": "LABS",
            "brand_slug": brand_slug,
            "city_slug": "london",
            "lat": lat, "lng": lng,
            "about": "",
            "price": min_rate,
            "amenities": ["wifi", "power-backup", "lan", "charging"],
            "connectivity": "",
            "ext_image_folder_url": "",
            "cdn_ref": None,
            "image_urls": [],
            "drive_folder_id": None,
            "drive_folder_url": None,
            "super_area": "",
            "total_seatings": "",
        })
    return centres, None


def parse_xlsx_centres_direct(xlsx_bytes, provider_name="provider", override_brand_slug=""):
    """Parse an XLSX file directly with openpyxl, preserving image URLs in cells."""
    from openpyxl import load_workbook

    # Detect x+why format before loading the full workbook (avoids ghost-row hang)
    try:
        wb_probe = load_workbook(io.BytesIO(xlsx_bytes), data_only=True, read_only=True)
        sheet_names_lower = [s.lower() for s in wb_probe.sheetnames]
        wb_probe.close()
        if "site addresses" in sheet_names_lower:
            return _parse_xwhy_xlsx(xlsx_bytes, provider_name, override_brand_slug)
        if any("live availability" in s for s in sheet_names_lower):
            return _parse_runway_east_xlsx(xlsx_bytes, provider_name, override_brand_slug)
    except Exception:
        pass

    wb = load_workbook(io.BytesIO(xlsx_bytes), data_only=True)

    # Detect LABS broker format (Building + Desk Rate columns) before generic fallback
    for sheet_name in wb.sheetnames:
        if _detect_labs_broker_sheet(wb[sheet_name]) is not None:
            return _parse_labs_broker_xlsx(xlsx_bytes, provider_name, override_brand_slug)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        # Cap at 5000 rows to avoid hanging on ghost-row sheets (Excel max is 1M+)
        rows = list(ws.iter_rows(values_only=False, max_row=5000))
        if not rows:
            continue
        vals_rows = [[c.value for c in row] for row in rows]

        # Detect Workspace CRM (Dynamics 365) format
        str_rows = [[str(c) if c else "" for c in r] for r in vals_rows]
        crm_header_idx = _find_header_row(str_rows, {"Property", "ASK NetRSC PCM"})
        if crm_header_idx is None:
            crm_header_idx = _find_header_row(str_rows, {"Property", "Ask NetRSC PCM"})
        if crm_header_idx is not None:
            return _parse_workspace_crm(rows, crm_header_idx, provider_name, override_brand_slug, openpyxl_mode=True)

        # Detect workspace.co.uk format
        ws_header_idx = _find_header_row(str_rows, {"Building", "Address", "Sq. Ft.", "Desks From"})
        if ws_header_idx is None:
            ws_header_idx = _find_header_row(str_rows, {"Building", "Sq. Ft.", "Desks From", "Report pricing"})
        if ws_header_idx is not None:
            return _parse_workspace_uk_xlsx(rows, ws_header_idx, provider_name, override_brand_slug)

        # Detect Runway East format by content (SITE + £ PER DESK header with data following)
        if _detect_runway_east_sheet(ws) is not None:
            return _parse_runway_east_xlsx(xlsx_bytes, provider_name, override_brand_slug)

        # Generic format — fall back to CSV conversion
        header_row_idx = None
        for ri, row in enumerate(vals_rows[:10]):
            v = [str(c).lower().strip() if c else "" for c in row]
            if any(x in v for x in ["centre_name", "building", "name", "centre name"]):
                header_row_idx = ri
                break
        if header_row_idx is not None:
            headers = [str(c).strip() if c else f"col{ci}" for ci, c in enumerate(vals_rows[header_row_idx])]
            csv_lines = [",".join(f'"{h}"' for h in headers)]
            for row in vals_rows[header_row_idx + 1:]:
                if all(c is None for c in row):
                    continue
                csv_lines.append(",".join(f'"{str(c) if c is not None else ""}"' for c in row))
            return parse_csv_to_centres("\n".join(csv_lines), provider_name, override_brand_slug)

    return [], "Could not find a recognisable data sheet in the Excel file"

def _detect_runway_east_sheet(ws):
    """
    Scan the first 20 rows of a worksheet for a Runway East-style header:
    must contain 'SITE' and a '£ PER DESK' (or similar) column, with actual
    centre data in the rows that follow.

    Returns (header_row_idx_0based, site_col, per_desk_col, office_col) or None.
    header_row_idx is 0-based; data starts at openpyxl row header_row_idx+2 (1-based).
    """
    all_rows = list(ws.iter_rows(min_row=1, max_row=20, values_only=True))
    for ri, row in enumerate(all_rows):
        vals = [str(v).strip().lower() if v is not None else "" for v in row]
        if "site" not in vals:
            continue
        if not any("per desk" in v for v in vals):
            continue
        sc = vals.index("site")
        pdc = next(i for i, v in enumerate(vals) if "per desk" in v)
        oc = next((i for i, v in enumerate(vals) if v == "office"), None)
        # Confirm actual data follows: next non-blank row must have a string at site_col
        for next_row in all_rows[ri + 1:ri + 4]:
            if sc >= len(next_row):
                continue
            candidate = str(next_row[sc]).strip() if next_row[sc] is not None else ""
            if candidate and candidate.lower() not in ("site", "office", "none", ""):
                return ri, sc, pdc, oc
    return None

def _parse_runway_east_xlsx(xlsx_bytes, provider_name, override_brand_slug):
    """
    Parser for Runway East "X LIVE Availability" sheets.
    Format: SITE | OFFICE | # OF DESKS | OFFICE SIZE | PRICE PER MONTH | £ PER DESK | AVAILABLE FROM ...
    Each row is one office option; group by SITE and take the minimum £ PER DESK
    across private-office rows (hot desks / dedicated desks are excluded).
    Scans all sheets and picks the one whose name contains 'london', falling back
    to whichever sheet the pattern is detected in first.
    """
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(xlsx_bytes), data_only=True)

    _HOT_DESK_NAMES = re.compile(r'hot\s*desk|dedicated\s*desk|day\s*pass|flexi|hot\s*office', re.I)

    # Prefer London sheet; fall back to first sheet where pattern is detected
    target_ws = None
    header_idx = site_col = per_desk_col = office_col = None

    for preferred in [True, False]:
        for name in wb.sheetnames:
            is_london = "london" in name.lower()
            if preferred and not is_london:
                continue
            ws = wb[name]
            result = _detect_runway_east_sheet(ws)
            if result:
                target_ws = ws
                header_idx, site_col, per_desk_col, office_col = result
                break
        if target_ws:
            break

    if target_ws is None:
        return [], "Could not find SITE / £ PER DESK header in any sheet"

    # Group per-desk prices by site, skipping hot-desk rows
    site_options = {}  # site_name -> [per_desk_price, ...]
    # openpyxl min_row is 1-based; header is at 0-based index header_idx → 1-based header_idx+1
    # data starts one row after the header → 1-based header_idx+2
    for row in target_ws.iter_rows(min_row=header_idx + 2, values_only=True):
        if site_col >= len(row):
            continue
        site = str(row[site_col]).strip() if row[site_col] is not None else ""
        if not site or site.lower() in ("site", "none", ""):
            continue
        office_name = str(row[office_col]).strip() if office_col is not None and office_col < len(row) and row[office_col] else ""
        if _HOT_DESK_NAMES.search(office_name):
            continue
        try:
            pd_val = row[per_desk_col] if per_desk_col < len(row) else None
            if pd_val is None:
                continue
            per_desk = float(str(pd_val).replace(',', '').replace('£', '').strip())
            if per_desk <= 0:
                continue
        except (ValueError, TypeError):
            continue
        site_options.setdefault(site, []).append(per_desk)

    if not site_options:
        return [], "Runway East sheet parsed but no price data found"

    brand_slug = override_brand_slug or "runway-east"
    building_name = provider_name or "Runway East"
    centres = []
    for i, (site_name, pd_prices) in enumerate(site_options.items()):
        min_pd = int(min(pd_prices))
        centres.append({
            "id": i + 1,
            "name": site_name,
            "address": "",
            "building_name": building_name,
            "brand_slug": brand_slug,
            "city_slug": "london",
            "lat": None, "lng": None,
            "about": "",
            "connectivity": "",
            "amenities": [],
            "price": min_pd,
            "image_urls": [],
            "ext_image_folder_url": "",
            "drive_folder_url": None,
            "cdn_ref": None,
            "_reviewed": False,
        })
    return centres, None

def _parse_workspace_uk_xlsx(openpyxl_rows, header_idx, provider_name, override_brand_slug):
    """Workspace.co.uk parser using openpyxl rows to preserve image URLs in cells."""
    header_vals = [str(c.value).strip() if c.value else "" for c in openpyxl_rows[header_idx]]

    def col(name):
        # Trim trailing spaces from header names when matching
        clean = [h.strip() for h in header_vals]
        try:
            return clean.index(name)
        except ValueError:
            return None

    bldg_col = col("Building")
    addr_col = col("Address")
    sqft_col = col("Sq. Ft.")
    desks_col = col("Desks From")
    price_col = col("Report pricing")
    img_col = col("Unit Image")
    floorplan_col = col("Unit Floorplan")

    if bldg_col is None:
        return [], "Could not find 'Building' column"

    buildings = {}
    for row in openpyxl_rows[header_idx + 1:]:
        def cv(idx):
            if idx is None or idx >= len(row):
                return ""
            v = row[idx].value
            return str(v).strip() if v is not None else ""

        bldg_raw = cv(bldg_col)
        # Strip "Virtual Tour" hyperlink text embedded in building name cells
        bldg = re.split(r'\n|\\n', bldg_raw)[0].strip()
        bldg = re.sub(r'\s*virtual\s*tour\s*$', '', bldg, flags=re.IGNORECASE).strip()
        addr = cv(addr_col)
        if not bldg:
            continue
        if addr and not LONDON_POSTCODE_RE.search(addr):
            continue

        price_raw = re.sub(r'[^\d.]', '', cv(price_col).replace('Â£','').replace('£','').replace(',',''))
        try:
            price = int(float(price_raw)) if price_raw and float(price_raw) > 0 else 0
        except ValueError:
            price = 0

        sqft_raw = cv(sqft_col)
        try:
            sqft = int(re.sub(r'[^\d]', '', sqft_raw)) if re.search(r'\d', sqft_raw) else 0
        except Exception:
            sqft = 0

        desks_raw = cv(desks_col)
        try:
            _dm = re.search(r'(\d+)\s*[-–]\s*(\d+)', desks_raw)
            if _dm:
                desks = round((int(_dm.group(1)) + int(_dm.group(2))) / 2)
            else:
                desks = int(re.sub(r'[^\d]', '', desks_raw)) if re.search(r'\d', desks_raw) else 0
        except Exception:
            desks = 0

        # Extract image URL — Unit Image only (never floorplans)
        img_url = ""
        if img_col is not None and img_col < len(row):
            candidate = _cell_url(row[img_col])
            if candidate and not _is_floorplan_url(candidate):
                img_url = candidate

        key = bldg
        if key not in buildings:
            buildings[key] = {"name": bldg, "address": addr, "sqft": 0, "desks": 0,
                               "options": [], "image_urls": []}
        buildings[key]["sqft"] += sqft
        buildings[key]["desks"] += desks
        if price > 0 and desks > 0:
            buildings[key]["options"].append((price, desks))
        if img_url and img_url not in buildings[key]["image_urls"]:
            buildings[key]["image_urls"].append(img_url)

    brand_slug = override_brand_slug or "workspace"
    building_name = provider_name or "Workspace"
    centres = []
    for i, b in enumerate(buildings.values()):
        per_desk_prices = [p / d for p, d in b["options"] if p > 0 and d >= 1 and 50 < p / d < 10000]
        min_price = int(min(per_desk_prices)) if per_desk_prices else 0
        display_name = re.sub(r'^[A-Z]{1,3}\s*[-–]\s*', '', b["name"]).strip()
        centres.append({
            "id": i + 1,
            "name": building_name,
            "address": b["address"],
            "building_name": display_name,
            "brand_slug": brand_slug,
            "city_slug": "london",
            "lat": None, "lng": None,
            "about": "",
            "price": min_price,
            "amenities": ["wifi", "power-backup", "lan", "charging", "breakout-recreational-area", "conference-room"],
            "connectivity": "",
            "ext_image_folder_url": "",
            "cdn_ref": None,
            "image_urls": b.get("image_urls", []),
            "drive_folder_id": None,
            "drive_folder_url": None,
            "super_area": b["sqft"] if b["sqft"] else "",
            "total_seatings": b["desks"] if b["desks"] else "",
        })
    return centres, None

def parse_excel_file(file_bytes):
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        header_row_idx = None
        for ri, row in enumerate(rows[:10]):
            vals = [str(c).lower().strip() if c else "" for c in row]
            if any(v in vals for v in ["centre_name", "building", "name", "centre name"]):
                header_row_idx = ri
                break
        if header_row_idx is not None:
            headers = [str(c).strip() if c else f"col{ci}" for ci, c in enumerate(rows[header_row_idx])]
            csv_lines = [",".join(f'"{h}"' for h in headers)]
            for row in rows[header_row_idx + 1:]:
                if all(c is None for c in row):
                    continue
                csv_lines.append(",".join(f'"{str(c) if c is not None else ""}"' for c in row))
            return "\n".join(csv_lines), None
    return None, "Could not find a recognisable data sheet in the Excel file"

def _is_login_page(html_text):
    """Heuristic: does this HTML look like a login/password wall?"""
    lower = html_text.lower()
    indicators = [
        '<input' in lower and 'password' in lower,
        'enter password' in lower,
        'please log in' in lower,
        'please sign in' in lower,
        'login required' in lower,
        'authentication required' in lower,
        'protected by' in lower and 'password' in lower,
    ]
    return sum(indicators) >= 1


_LOAD_MORE_RE = re.compile(
    r'^(load\s*more|show\s*more|view\s*more|see\s*more|load\s*all|more\s*results|'
    r'next\s*page|show\s*all|view\s*all|load\s*next)$', re.I
)
_LISTING_URL_RE = re.compile(
    r'/(workspaces?|locations?|spaces?|offices?|centres?|buildings?|'
    r'london[-_]workspaces?|all[-_]spaces?|find[-_]a[-_]space|'
    r'our[-_]spaces?|our[-_]locations?|explore)(/?)$', re.I
)


def scrape_listing_page(url, auth=None):
    """
    Scrape a listing/index page that shows multiple workspace cards.
    Uses Playwright to:
      1. Click 'Load more' / 'Show more' buttons until all items appear
      2. Collect all unique links to individual space detail pages
    Returns (list_of_urls, error_string).
    """
    from urllib.parse import urljoin, urlparse
    headers = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 Chrome/120 Safari/537.36"}
    req_auth = (auth["username"], auth.get("password", "")) if auth and auth.get("username") else None

    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            ctx_opts = {"user_agent": headers["User-Agent"]}
            if auth and auth.get("username"):
                ctx_opts["http_credentials"] = {"username": auth["username"], "password": auth.get("password", "")}
            context = browser.new_context(**ctx_opts)
            pw_page = context.new_page()
            pw_page.goto(url, wait_until="domcontentloaded", timeout=30000)
            pw_page.wait_for_timeout(2000)

            # Click Load more / Show more until button disappears or max 30 clicks
            clicks = 0
            while clicks < 30:
                btn = None
                for selector in [
                    'button:has-text("Load more")', 'button:has-text("Show more")',
                    'button:has-text("View more")', 'button:has-text("See more")',
                    'button:has-text("Load all")', 'button:has-text("Load More")',
                    'button:has-text("Show More")', 'a:has-text("Load more")',
                    'a:has-text("Show more")', '[class*="load-more"]', '[class*="loadmore"]',
                ]:
                    try:
                        el = pw_page.query_selector(selector)
                        if el and el.is_visible():
                            btn = el
                            break
                    except Exception:
                        pass
                if not btn:
                    break
                try:
                    btn.scroll_into_view_if_needed()
                    btn.click()
                    pw_page.wait_for_timeout(1800)
                    clicks += 1
                except Exception:
                    break

            # Extract all links from the page
            parsed_base = urlparse(url)
            base_path = parsed_base.path.rstrip('/')
            base_domain = f"{parsed_base.scheme}://{parsed_base.netloc}"

            # Get card links from main content only.
            # Strategy: prefer links with NO direct innerText (these are card/image links to
            # individual spaces). Links with text are usually area-hub or filter links.
            # Falls back to all main-content links if no empty-text links found.
            hrefs = pw_page.evaluate("""
                () => {
                    const mainEl = document.querySelector('main, [role=main], #main, .main');
                    const root = mainEl || document.body;
                    const allLinks = Array.from(root.querySelectorAll('a[href]'));

                    // Skip nav/header/footer even within main
                    const navSet = new Set();
                    root.querySelectorAll('nav a, header a, footer a, [role=navigation] a').forEach(a => navSet.add(a));

                    const bodyLinks = allLinks.filter(a => !navSet.has(a));

                    // Card links typically have no direct text (content is in nested elements)
                    const cardLinks = bodyLinks.filter(a => !a.innerText.trim());
                    if (cardLinks.length >= 3) {
                        return cardLinks.map(a => a.getAttribute('href'));
                    }
                    // Fallback: all body links
                    return bodyLinks.map(a => a.getAttribute('href'));
                }
            """)
            browser.close()

        # Filter to links that look like sub-pages of this listing
        seen = set()
        space_urls = []
        for href in hrefs:
            if not href:
                continue
            # Make absolute
            if href.startswith('/'):
                full = base_domain + href
            elif href.startswith('http'):
                full = href
            else:
                full = urljoin(url, href)

            p2 = urlparse(full)
            # Must be same domain
            if p2.netloc != parsed_base.netloc:
                continue
            path = p2.path.rstrip('/')
            # Must be a deeper path than the listing URL
            if not path.startswith(base_path + '/'):
                continue
            # Must add at least one more segment (not just anchor or query)
            suffix = path[len(base_path):]
            if not suffix or suffix == '/':
                continue
            # Skip obvious non-space paths
            if any(x in path.lower() for x in ['/blog', '/news', '/about', '/contact',
                                                '/faq', '/help', '/terms', '/privacy',
                                                '/careers', '/login', '/signup']):
                continue
            canonical = full.split('?')[0].split('#')[0]
            if canonical not in seen:
                seen.add(canonical)
                space_urls.append(canonical)

        return space_urls, None

    except Exception as e:
        return [], str(e)


def is_listing_url(url):
    """Heuristic: does this URL look like a listing/index page rather than a detail page?"""
    return bool(_LISTING_URL_RE.search(url))


def scrape_single_space(url, auth=None):
    """
    Scrape a single workspace detail page and return one centre dict.
    Returns (centre_dict, error_string). centre_dict has name/address/price/image_urls/image_download_urls.
    Tries requests first (fast), falls back to Playwright only if the page needs JS rendering.
    """
    from urllib.parse import urljoin
    headers = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 Chrome/120 Safari/537.36"}
    req_auth = (auth["username"], auth.get("password", "")) if auth and auth.get("username") else None
    html = None

    # ── Step 1: try plain requests first (fast, ~2–5s) ────────────────────────
    try:
        r = requests.get(url, timeout=20, headers=headers, auth=req_auth)
        if r.status_code == 401:
            return None, "__needs_auth__"
        if r.status_code == 200:
            html = r.text
    except Exception:
        pass

    # ── Step 2: if page looks empty / JS-only, try Playwright ─────────────────
    needs_js = not html or len(html) < 2000 or (
        html and "<body" in html and html.count("<img") == 0 and "react" in html.lower()
    )
    if needs_js:
        try:
            from playwright.sync_api import sync_playwright
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                ctx_opts = {}
                if auth and auth.get("username"):
                    ctx_opts["http_credentials"] = {"username": auth["username"], "password": auth.get("password", "")}
                context = browser.new_context(user_agent=headers["User-Agent"], **ctx_opts)
                pw_page = context.new_page()
                # domcontentloaded is much faster than networkidle
                pw_page.goto(url, wait_until="domcontentloaded", timeout=20000)
                pw_page.wait_for_timeout(800)
                html = pw_page.content()
                browser.close()
        except Exception:
            pass

    if not html:
        return None, "Could not fetch page"

    if _is_login_page(html) and not auth:
        return None, "__needs_auth__"

    soup = BeautifulSoup(html, "lxml")
    for tag in soup(["script", "style", "noscript", "nav", "footer", "header"]):
        tag.decompose()

    # ── Name ─────────────────────────────────────────────────────────────────
    _SEO_FILLER = re.compile(
        r'\b(private|flexible|serviced|managed|coworking|office\s*space|workspace|'
        r'for\s*rent|to\s*let|available|at\s+\w+|near\s+\w+|london)\b', re.I
    )

    _NAME_PREFIX_RE = re.compile(
        r'^(workspaces?\s+in\s*|offices?\s+in\s*|spaces?\s+in\s*|'
        r'coworking\s+in\s*|flexible\s+offices?\s+in\s*)', re.I
    )

    def _clean_name(raw):
        # Strip " | …" or " - …" suffixes (site name after pipe/dash)
        cleaned = re.split(r'\s*[|–—]\s*', raw)[0].strip()
        # Strip "Workspaces in …" / "Offices in …" SEO prefixes
        cleaned = _NAME_PREFIX_RE.sub('', cleaned).strip()
        # If it still looks like an SEO title (lots of filler words), return empty
        words = cleaned.split()
        filler_count = sum(1 for w in words if _SEO_FILLER.search(w))
        if filler_count >= 2 or len(cleaned) > 60:
            return ""
        return cleaned

    name = ""
    # h1 is usually the most accurate space name on a detail page
    h1 = soup.find("h1")
    if h1:
        name = _clean_name(h1.get_text(strip=True))
    # og:title fallback
    if not name:
        og_title = soup.find("meta", property="og:title")
        if og_title and og_title.get("content"):
            name = _clean_name(og_title["content"].strip())
    # <title> fallback
    if not name:
        title_tag = soup.find("title")
        if title_tag:
            name = _clean_name(title_tag.get_text(strip=True))
    # Derive location from URL slug; append only if the name contains no location hint
    slug = url.rstrip("/").split("/")[-1].replace("-", " ").replace("_", " ").title()
    if not name:
        name = slug
    else:
        # Only append slug if none of its words appear in the name already
        slug_words = [w for w in slug.lower().split() if len(w) > 3]
        already_there = any(w in name.lower() for w in slug_words)
        if slug and not already_there:
            name = f"{name} {slug}"

    # ── Address ───────────────────────────────────────────────────────────────
    address = ""
    # JSON-LD structured data is the most reliable source
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string or "")
            items = data if isinstance(data, list) else [data]
            for item in items:
                addr_obj = item.get("address", {})
                if isinstance(addr_obj, dict):
                    parts = [addr_obj.get("streetAddress",""), addr_obj.get("addressLocality",""),
                             addr_obj.get("postalCode","")]
                    candidate = ", ".join(p for p in parts if p)
                    if candidate:
                        address = candidate
                        break
                elif isinstance(addr_obj, str) and addr_obj:
                    address = addr_obj
                    break
        except Exception:
            pass
        if address:
            break

    if not address:
        # Look for <address> tags or elements with address-like classes/content
        for el in soup.find_all(["address"] + list(soup.find_all(attrs={"class": re.compile(r'address|location|postcode', re.I)}))):
            text = el.get_text(", ", strip=True)
            if re.search(r'\b([A-Z]{1,2}\d{1,2}[\s\d][A-Z]{2}|street|road|lane|avenue|place|square|EC|WC|SE|SW|N\d|E\d|W\d)\b', text, re.I):
                address = text[:150]
                break

    if not address:
        # Scan all text nodes for UK postcode or street patterns
        page_text = soup.get_text(separator="\n", strip=True)
        for line in page_text.splitlines():
            line = line.strip()
            if 10 < len(line) < 120 and re.search(
                r'\b(street|road|lane|avenue|place|square|[A-Z]{1,2}\d[\dA-Z]?\s*\d[A-Z]{2})\b', line, re.I
            ):
                address = line
                break

    # ── Price ─────────────────────────────────────────────────────────────────
    price = 0
    page_text_full = soup.get_text(separator=" ", strip=True)

    # Patterns that indicate a price is NOT for an office/desk (checked against BEFORE context)
    _SKIP_PRICE_CTX = re.compile(
        r'(hourly|per\s*hour|/\s*hr|hour\s*hire|meeting\s*room|event\s*space|'
        r'virtual\s*office|virtual\s*address|fora\s*virtual|fora\s*roam|fora\s*owned|'
        r'day\s*pass|hot\s*desk(?!\s*office)|flexi\s*desk|membership|'
        r'per\s*day|daily|drop.?in|\broam\b|\bvirtual\b)', re.I
    )
    # Patterns that confirm a price IS for an office/desk
    _OFFICE_PRICE_CTX = re.compile(
        r'(office|desk|workspace|cowork|private\s*suite|average\s*monthly|per\s*month|'
        r'pcm|monthly\s*price|from\s*£)', re.I
    )

    # Only look at BEFORE context for each price — avoids bleed from adjacent price lines
    office_prices = []
    fallback_prices = []
    lines = page_text_full.replace('\n', ' ')
    for m in re.finditer(r'[£$€]\s*([\d,]+)', lines):
        try:
            val = int(m.group(1).replace(",", ""))
        except ValueError:
            continue
        if not (100 < val < 50000):
            continue
        # Only look at immediate BEFORE context (50 chars) — avoids bleed from adjacent sentences
        before = lines[max(0, m.start() - 50):m.start()]
        if _SKIP_PRICE_CTX.search(before):
            continue
        if _OFFICE_PRICE_CTX.search(before):
            office_prices.append(val)
        else:
            fallback_prices.append(val)

    if office_prices:
        price = min(office_prices)
    elif fallback_prices:
        price = min(fallback_prices)

    # ── Amenities ─────────────────────────────────────────────────────────────
    amenities = list(detect_amenities_from_text(page_text_full))
    # Always include baseline per onboarding instructions: wifi + power-backup + lan + charging
    for base in ("wifi", "power-backup", "lan", "charging"):
        if base not in amenities:
            amenities.insert(0, base)
    # Return in approved order
    amenities = [slug for slug, _ in APPROVED_AMENITIES if slug in set(amenities)]

    # ── Images ────────────────────────────────────────────────────────────────
    image_urls = []
    image_download_urls = []  # zip / gallery download links

    # og:image first
    og_img = soup.find("meta", property="og:image")
    if og_img and og_img.get("content", "").startswith("http"):
        image_urls.append(og_img["content"])

    # Scan <a> tags for downloadable image archives or gallery links
    _DL_EXT = re.compile(r'\.(zip|tar\.gz|rar|7z)(\?|$)', re.I)
    _DL_TEXT = re.compile(r'download.*(image|photo|picture|gallery|media)|'
                          r'(image|photo|picture|gallery|media).*download', re.I)
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if not href.startswith("http"):
            href = urljoin(url, href)
        link_text = a.get_text(strip=True)
        if _DL_EXT.search(href) or _DL_TEXT.search(link_text) or _DL_TEXT.search(href):
            if href not in image_download_urls:
                image_download_urls.append(href)

    # All <img> tags with a meaningful src
    for img in soup.find_all("img", src=True):
        src = img["src"]
        if not src.startswith("http"):
            src = urljoin(url, src)
        # Skip tiny icons, logos, SVGs, tracking pixels
        try:
            w = int(img.get("width") or 0)
        except (ValueError, TypeError):
            w = 0
        try:
            h = int(img.get("height") or 0)
        except (ValueError, TypeError):
            h = 0
        if w and w < 100:
            continue
        if h and h < 100:
            continue
        if any(x in src.lower() for x in [".svg", "logo", "icon", "pixel", "tracking", "1x1", "spacer"]):
            continue
        if src not in image_urls:
            image_urls.append(src)
        if len(image_urls) >= 12:
            break

    centre = {
        "name": name,
        "address": address,
        "price": price,
        "amenities": amenities,
        "image_urls": image_urls,
        "image_download_urls": image_download_urls,
    }
    return centre, None


def scrape_website(url, auth=None):
    headers = {"User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 Chrome/120 Safari/537.36"}
    html = None

    # Try Playwright first (handles JS-rendered pages)
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            ctx_opts = {}
            if auth and auth.get("username"):
                ctx_opts["http_credentials"] = {"username": auth["username"], "password": auth.get("password", "")}
            context = browser.new_context(user_agent=headers["User-Agent"], **ctx_opts)
            page = context.new_page()
            page.goto(url, wait_until="networkidle", timeout=30000)
            # Scroll to trigger lazy loading
            page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            page.wait_for_timeout(2000)
            html = page.content()
            browser.close()
    except Exception:
        pass

    # Fallback to requests
    if not html:
        try:
            req_auth = (auth["username"], auth.get("password", "")) if auth and auth.get("username") else None
            r = requests.get(url, timeout=25, headers=headers, auth=req_auth)
            if r.status_code == 401:
                return None, "__needs_auth__"
            if r.status_code != 200:
                return None, f"Could not fetch page (HTTP {r.status_code})"
            html = r.text
        except Exception as e:
            return None, str(e)

    # Check if Playwright landed on a login wall
    if html and _is_login_page(html) and not auth:
        return None, "__needs_auth__"

    soup = BeautifulSoup(html, "lxml")
    return _deep_scrape(soup, url, headers), None

def _is_office_type_name(name):
    """Returns True if the name looks like an office size/type, not a location."""
    patterns = [
        r'^\d+\s+(workstation|desk|person|seat|people)',
        r'workstation(s)?\s+office',
        r'person\s+office',
        r'hot\s?desk',
        r'private\s+office',
        r'(small|medium|large|xl|xxl)\s+(office|suite)',
        r'^\d+\s+sqft',
        r'suite\s+\d+',
        r'^(open plan|coworking|flexi|flex|day pass)',
    ]
    lower = name.lower()
    return any(re.search(p, lower) for p in patterns)

def _looks_like_location(name):
    """Returns True if the name looks like a place/location."""
    location_words = [
        "street", "road", "lane", "avenue", "place", "square", "house", "court",
        "close", "way", "walk", "gate", "bridge", "cross", "station", "wharf",
        "gardens", "park", "tower", "hill", "circus", "yard", "row",
        # London areas
        "shoreditch", "soho", "city", "canary wharf", "westminster", "mayfair",
        "islington", "hackney", "bermondsey", "southwark", "vauxhall",
        "victoria", "paddington", "marylebone", "kensington", "chelsea",
        "holborn", "farringdon", "moorgate", "aldgate", "liverpool street",
        "london bridge", "waterloo", "brixton", "camden", "angel",
        "hammersmith", "old street", "bethnal green", "whitechapel",
        "stratford", "canary", "greenwich", "deptford", "lewisham",
        "wimbledon", "richmond", "putney", "fulham", "clapham",
    ]
    lower = name.lower()
    return any(w in lower for w in location_words)

def _deep_scrape(soup, base_url, headers):
    from urllib.parse import urljoin

    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()

    centres_found = []
    seen_names = set()

    skip_words = {"home", "about", "contact", "menu", "search", "login", "sign in", "sign up",
                  "blog", "news", "privacy", "cookies", "terms", "faq", "help", "careers",
                  "sitemap", "back", "next", "previous", "view", "see all", "learn more",
                  "find out", "read more", "book", "enquire", "get in touch", "available",
                  "immediately", "tbc", "january", "february", "march", "april", "may", "june",
                  "july", "august", "september", "october", "november", "december"}

    def add_centre(name, address="", price=0):
        clean = name.strip()
        if not clean or len(clean) < 3 or len(clean) > 100:
            return
        if clean.lower() in seen_names:
            return
        if clean.lower() in skip_words:
            return
        # Skip if it looks like an office type/size (e.g. "2 Workstations Office")
        if _is_office_type_name(clean):
            return
        # Skip pure numbers, prices, or sizes
        if re.match(r'^[\d\s£$€,\.+VAT/]+$', clean):
            return
        seen_names.add(clean.lower())
        centres_found.append({"name": clean, "address": address.strip(), "price": price})

    # PRIORITY 1: Look for location/branch selector patterns
    # These appear as sidebar lists, tab navigation, or bullet lists with location names
    location_nav_selectors = [
        '[class*="location"]', '[class*="branch"]', '[class*="site"]',
        '[class*="nav"]', '[class*="sidebar"]', '[class*="filter"]',
        '[class*="select"]', 'ul', 'ol',
    ]
    location_candidates = []
    for selector in location_nav_selectors:
        for container in soup.select(selector):
            items = container.find_all(["li", "a", "button", "span", "div"], recursive=False)
            if 2 <= len(items) <= 20:
                texts = [el.get_text(strip=True) for el in items if el.get_text(strip=True)]
                # Check if all items look like locations (not office sizes)
                if texts and all(
                    not _is_office_type_name(t) and
                    len(t) > 2 and len(t) < 60 and
                    not re.match(r'^[\d\s£$€]+$', t)
                    for t in texts
                ):
                    # Check if items look like locations or are short proper-noun-style names
                    location_score = sum(1 for t in texts if _looks_like_location(t) or t[0].isupper())
                    if location_score >= len(texts) * 0.5:
                        location_candidates.append(texts)

    # Use the most location-like group of items
    if location_candidates:
        # Pick the candidate group that has the most location-matching names
        best = max(location_candidates, key=lambda g: sum(1 for t in g if _looks_like_location(t)))
        for name in best:
            add_centre(name)

    # PRIORITY 2: Structured data (JSON-LD)
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string or "")
            if isinstance(data, list):
                items = data
            else:
                items = [data]
            for item in items:
                if item.get("@type") in ("LocalBusiness", "OfficeBuilding", "Place", "Organization"):
                    name = item.get("name", "")
                    addr_obj = item.get("address", {})
                    addr = " ".join(filter(None, [
                        addr_obj.get("streetAddress",""),
                        addr_obj.get("addressLocality",""),
                        addr_obj.get("postalCode","")
                    ])) if isinstance(addr_obj, dict) else str(addr_obj)
                    add_centre(name, addr)
                if item.get("@type") == "ItemList":
                    for el in item.get("itemListElement", []):
                        n = el.get("name") or (el.get("item") or {}).get("name", "")
                        if n and not _is_office_type_name(n):
                            add_centre(n)
        except Exception:
            pass

    # PRIORITY 3: Table extraction
    for table in soup.find_all("table"):
        rows = table.find_all("tr")
        if len(rows) < 2:
            continue
        header_cells = [td.get_text(strip=True).lower() for td in rows[0].find_all(["th","td"])]
        name_col = next((i for i, h in enumerate(header_cells)
                        if any(k in h for k in ["name","centre","building","location","space","property"])), None)
        addr_col = next((i for i, h in enumerate(header_cells) if "address" in h or "street" in h), None)
        price_col = next((i for i, h in enumerate(header_cells)
                         if any(k in h for k in ["price","cost","rent","£","from","monthly"])), None)
        if name_col is None:
            continue
        for row in rows[1:]:
            cells = row.find_all(["td","th"])
            if len(cells) <= name_col:
                continue
            name = cells[name_col].get_text(strip=True)
            addr = cells[addr_col].get_text(strip=True) if addr_col and len(cells) > addr_col else ""
            price_str = cells[price_col].get_text(strip=True) if price_col and len(cells) > price_col else "0"
            add_centre(name, addr, _parse_price_per_desk(price_str))

    # PRIORITY 4: Card-based for location cards (not office-type cards)
    if len(centres_found) < 2:
        card_selectors = [
            '[class*="location-card"]', '[class*="office-card"]', '[class*="centre"]',
            '[class*="property"]', '[class*="branch"]', 'article',
        ]
        for selector in card_selectors:
            for card in soup.select(selector):
                heading = card.find(["h1","h2","h3","h4","h5"])
                if not heading:
                    continue
                name = heading.get_text(strip=True)
                if _is_office_type_name(name):
                    continue
                addr = ""
                for el in card.find_all(["p","span","div","address"]):
                    text = el.get_text(strip=True)
                    if re.search(r'\b(street|road|lane|avenue|place|square|[A-Z]{1,2}\d{1,2})\b', text, re.I):
                        addr = text[:120]
                        break
                price = 0
                price_texts = card.find_all(string=re.compile(r'[£$€]\s*[\d,]+'))
                if price_texts:
                    # For each price element use its surrounding text to derive per-desk price
                    per_desk_candidates = []
                    for pt in price_texts:
                        # Use the parent element text for context (desk count may be nearby)
                        context = pt.parent.get_text(" ", strip=True) if pt.parent else str(pt)
                        pd = _parse_price_per_desk(context)
                        if pd > 0:
                            per_desk_candidates.append(pd)
                    price = min(per_desk_candidates) if per_desk_candidates else 0
                add_centre(name, addr, price)
            if len(centres_found) >= 2:
                break

    # PRIORITY 5: Named anchor links that look like locations
    if len(centres_found) < 2:
        for a in soup.find_all("a", href=True):
            text = a.get_text(strip=True)
            if (5 < len(text) < 60 and
                _looks_like_location(text) and
                not _is_office_type_name(text)):
                add_centre(text)

    # ── Price fallback: scan raw page text for "N desks … £X" patterns ──────────
    # This is more reliable than element-context lookups because the desk count and
    # price are often in sibling DOM nodes (e.g. "3 Desks" in one <span>, "£1,400 pcm"
    # in another), so parent.get_text() only sees one of them.
    _HOT_DESK_CTX_RE = re.compile(
        r'hot\s*desk|day\s*pass|flexi\b|membership|per\s*day|daily|drop[\s-]?in', re.I
    )
    # Match "N desk(s) … £PRICE" within 120 chars, or "£PRICE … N desk(s)" within 120 chars
    _OPTION_PATTERN = re.compile(
        r'(\d+)\s*[-–|]?\s*desks?\b.{0,120}?£\s*([\d,]+)'
        r'|£\s*([\d,]+).{0,120}?\b(\d+)\s*[-–|]?\s*desks?\b',
        re.I | re.S
    )
    page_text = soup.get_text(separator=" ", strip=True)
    page_per_desk_candidates = []

    for m in _OPTION_PATTERN.finditer(page_text):
        # Skip if surrounding text looks like a hot-desk / membership product
        start = max(0, m.start() - 60)
        snippet = page_text[start: m.end() + 60]
        if _HOT_DESK_CTX_RE.search(snippet):
            continue
        if m.group(1) and m.group(2):          # "N desks … £PRICE"
            desks = int(m.group(1))
            price = int(m.group(2).replace(',', ''))
        elif m.group(3) and m.group(4):        # "£PRICE … N desks"
            price = int(m.group(3).replace(',', ''))
            desks = int(m.group(4))
        else:
            continue
        desks = max(desks, 1)
        per_desk = price / desks
        if 50 < per_desk < 10000:
            page_per_desk_candidates.append(per_desk)

    # Also sweep element-level context for any remaining £ strings (single-desk options etc.)
    for price_el in soup.find_all(string=re.compile(r'[£$€]\s*[\d,]+')):
        context = price_el.parent.get_text(" ", strip=True) if price_el.parent else str(price_el)
        if _HOT_DESK_CTX_RE.search(context):
            continue
        pd = _parse_price_per_desk(context)
        if pd > 0:
            page_per_desk_candidates.append(pd)

    if page_per_desk_candidates and centres_found:
        # Drop outliers below 25 % of median to filter stray membership/hot-desk prices
        if len(page_per_desk_candidates) >= 3:
            import statistics
            med = statistics.median(page_per_desk_candidates)
            page_per_desk_candidates = [p for p in page_per_desk_candidates if p >= med * 0.25]

        if page_per_desk_candidates:
            min_per_desk = int(min(page_per_desk_candidates))
            for c in centres_found:
                if not c.get("price"):
                    c["price"] = min_per_desk

    if centres_found:
        return json.dumps({"scraped": True, "centres": centres_found[:30]})

    # Fallback: raw text
    text = soup.get_text(separator="\n", strip=True)
    return json.dumps({"scraped": False, "raw_text": text[:8000]})

def _parse_price(s):
    if not s:
        return 0
    # Remove currency symbols/spaces, keep digits/commas/dots for decimal handling
    cleaned = re.sub(r'[£$€\s]', '', str(s))
    m = re.search(r'[\d,]+(?:\.\d+)?', cleaned)
    if m:
        try:
            return int(round(float(m.group().replace(',', ''))))
        except ValueError:
            pass
    return 0

# Matches desk/seat/person counts in text near a price, e.g. "for 3 people", "2 desk office", "seats 4"
_DESK_COUNT_RE = re.compile(
    r'(\d+)\s*[-\s]?\s*(desk|seat|person|people|workstation|pax|office for\s+\d+)',
    re.I
)
# Detects if a price string is already stated as per-desk
_PER_DESK_INDICATOR_RE = re.compile(
    r'per\s*(desk|seat|person|person/month|desk/month)|/\s*(desk|seat|person)',
    re.I
)

def _parse_price_per_desk(text):
    """
    Given a text snippet that may contain a price and optionally a desk/person count,
    return the estimated per-desk monthly price (int), or 0 if unparseable.

    Logic:
    - If text says "per desk" / "per person" → raw price IS per-desk already.
    - Otherwise find the price and the nearest desk count; per_desk = price / desks.
    - Falls back to raw price if no desk count found (assumes 1 desk).
    """
    text = str(text)
    price_match = re.search(r'[£$€]?\s*([\d,]+)', text)
    if not price_match:
        return 0
    try:
        price = int(float(price_match.group(1).replace(',', '')))
    except ValueError:
        return 0
    if price <= 0:
        return 0

    # If already stated as per-desk, return directly (with sanity check)
    if _PER_DESK_INDICATOR_RE.search(text):
        return price if 50 < price < 10000 else 0

    # Look for a desk/person count in the same text
    desk_match = _DESK_COUNT_RE.search(text)
    desks = int(desk_match.group(1)) if desk_match else 1
    desks = max(desks, 1)

    per_desk = price / desks
    return int(per_desk) if 50 < per_desk < 10000 else 0

# ── XLSX generation ──────────────────────────────────────────────────────────
XLSX_TABS = [
    "workspace", "commercial_leasing_workspace", "commercial_leasing_amenities",
    "commercial_leasing_inventories", "vo_workspace", "vo_amenities", "vo_price_plans",
    "vo_add_ons", "vo_documents", "dedicated_workspace", "dedicated_amenities",
    "dedicated_price_plans", "flexi_workspace", "flexi_amenities", "flexi_price_plans",
    "meeting_room_workspace", "meeting_room_amenities", "meeting_room_inventories",
    "managed_office_workspace", "managed_office_amenities", "managed_office_inventories",
    "event_space_workspace", "event_space_amenities", "event_space_inventories",
]

TAB_HEADERS = {
    "workspace": [
        "workspace_identifier", "name", "contact_emails", "contact_phones", "address",
        "city_slug", "loc_coordinates", "mapurl", "about", "spaceType", "products",
        "workspaceBrand_slug", "directions_connectivityDetails", "directions_nearestLandmark",
        "directions_nearestBus", "spaceDetails_light", "spaceDetails_sound", "spaceDetails_seat",
        "building_name", "tech_park_name", "operational_since_mm_yyyy", "image_folder_url",
        "ext_image_folder_url", "total_number_floors", "list_of_floors", "floor_configs",
        "floorplan_folder_url", "building_type", "super_area", "carpet_area",
        "total_seatings", "directions_nearestAirport",
    ],
    "dedicated_workspace": [
        "workspace_identifier", "status", "about", "promotionalOffers_title",
        "promotionalOffers_description", "promotionalOffers_type", "featureTags",
        "spaceType", "workDays", "startTime", "endTime", "image_folder_url", "popularity_score",
    ],
    "dedicated_amenities": [
        "workspace_identifier", "amenity_slug", "amenity_description", "is_amenity_paid", "selected_details",
    ],
    "dedicated_price_plans": [
        "workspace_identifier", "description", "unit", "paymentCycle", "seatType",
        "planAmenities", "amount", "capacity", "rackPrice", None, "inventoryCount",
        "inventoryAvailable", "imageUrl",
    ],
    "commercial_leasing_workspace": [
        "workspace_identifier", "about", "image_folder_url", "typical_floorplate_area",
        "building_grade", "developer_partner", "owner_partner", "managing_partner",
        "year_built", "key_tenants", "car_parking_ratio", "monthly_extra_car_park_rent",
        "maintenance_poc_name", "maintenance_poc_phone", "min_lock_in_months",
        "security_deposit_lock_in_months", "startTime", "endTime", "workDays", "popularity_score",
    ],
    "commercial_leasing_amenities": ["workspace_identifier", "amenity_slug", "is_amenity_paid", "selected_details"],
    "commercial_leasing_inventories": ["workspace_identifier", "monthly_rent_per_sqft", "monthly_maintenance_charges_per_sqft", "seatType"],
    "vo_workspace": ["workspace_identifier", "about", "property_type_enum", "tags_enum", "image_folder_url", "popularity_score", "display_name", "shopify_handle", "document_tat", "allow_payments"],
    "vo_amenities": ["workspace_identifier", "amenity_slug", "amenity_description", "is_amenity_paid", "selected_details"],
    "vo_price_plans": ["workspace_identifier", "payment_cycle_enum", "plan_slug", "price", "discounted_price", "assigned_seat"],
    "vo_add_ons": ["workspace_identifier", "add_on_type_enum"],
    "vo_documents": ["workspace_identifier", "doc_type", "doc_category", "draft_doc_url", "original_doc_url"],
    "flexi_workspace": ["workspace_identifier", "about", "spaceType", "space_category", "wifiDetails_locationId", "wifiDetails_group", "pinelabTID_web", "pinelabTID_api", "pinelabTID_store", "pinelabTID_physical", "offersNew_discount_and_cashback", "offersNew_Free_Beverages", "cover_charge_discount", "workDays", "startTime", "endTime", "image_folder_url", "popularity_score"],
    "flexi_amenities": ["workspace_identifier", "amenity_slug", "amenity_description", "is_amenity_paid", "selected_details"],
    "flexi_price_plans": ["workspace_identifier", "type", "paymentCycle", "count", "capacity", "minCount", "pricePerSeat", "rackPricePerSeat", "image", "externalInventoryId", "externalBuildingId", "Comments"],
    "meeting_room_workspace": ["workspace_identifier", "about", "popularity_score", "allow_bookings", "workDays", "startTime", "endTime"],
    "meeting_room_amenities": ["workspace_identifier", "amenity_slug", "amenity_description", "is_amenity_paid", "selected_details", None, "Note: Amenities details of meeting room workspace needs to be added only if the workspace is NOT present in Flexi. If workspace is present in Flexi, the amenities details for meeting room workspace will be directly fetched from flexi"],
    "meeting_room_inventories": ["workspace_identifier", "capacity", "rack_price_per_hour", "price_per_hour", "room_name", "floor_number", "usecases", "equipments", "allow_bookings", "image_folder_url"],
    "managed_office_workspace": ["workspace_identifier", "about", "workspaceFloors", "workDays", "startTime", "endTime", "image_folder_url", "popularity_score", "centre_type", "min_lockin_period_in_months", "min_number_of_seats"],
    "managed_office_amenities": ["workspace_identifier", "amenity_slug", "amenity_description", "is_amenity_paid", "selected_details"],
    "managed_office_inventories": ["workspace_identifier", "description", "unit", "paymentCycle", "seatType", "amount", "imageUrl"],
    "event_space_workspace": ["workspace_identifier", "about", "popularity_score", "byob_catering_available", "inhouse_catering_available", "liquor_license_available", "byob_catering_desc", "inhouse_catering_desc", "liquor_license_desc"],
    "event_space_amenities": ["workspace_identifier", "amenity_slug", "amenity_description", "is_amenity_paid", "selected_details", None, "Note: Amenities details of \"Event space\" needs to be added only if the workspace is NOT present in Flexi. If workspace is present in Flexi, the amenities details for \"Event space\" will be directly fetched from that"],
    "event_space_inventories": ["workspace_identifier", "capacity", "venue_type", "area_in_sqft", "price_per_hour", "rack_price_per_hour", "floor_number", "seating_options", "usecases", "equipments", "HVAC_start_time_mon_to_fri", "HVAC_end_time_mon_to_fri", "HVAC_start_time_sat_sun", "HVAC_end_time_sat_sun", "HVAC_charges", "image_folder_url"],
}

def generate_xlsx(centres, provider_name="provider", skip_drive_links=False):
    wb = Workbook()
    default_sheet = wb.active
    default_sheet.title = XLSX_TABS[0]

    for tab in XLSX_TABS[1:]:
        wb.create_sheet(tab)

    for tab in XLSX_TABS:
        ws = wb[tab]
        headers = TAB_HEADERS.get(tab, [])
        for ci, h in enumerate(headers, 1):
            ws.cell(row=1, column=ci, value=h)

    ws_tab = wb["workspace"]
    dw_tab = wb["dedicated_workspace"]
    da_tab = wb["dedicated_amenities"]
    dp_tab = wb["dedicated_price_plans"]

    ws_cols = TAB_HEADERS["workspace"]
    dw_cols = TAB_HEADERS["dedicated_workspace"]
    da_cols = TAB_HEADERS["dedicated_amenities"]
    dp_cols = TAB_HEADERS["dedicated_price_plans"]

    def ws_col(name):
        try:
            return ws_cols.index(name) + 1
        except ValueError:
            return None

    amenity_row = 2
    da_row = 2

    for centre in centres:
        wid = centre["id"]
        lat = centre.get("lat")
        lng = centre.get("lng")
        coords = f"{lng};{lat}" if lat and lng else ""
        mapurl = ""
        if lat and lng:
            n = centre["name"].replace(" ", "+")
            mapurl = f"https://www.google.com/maps/place/{n}/@{lat},{lng},17z"

        # Ensure about text is always populated — generate inline if enrichment was skipped
        about = centre.get("about") or generate_about_text(
            centre["name"], centre.get("address", ""),
            brand_slug=centre.get("brand_slug", ""),
            connectivity=centre.get("connectivity", ""),
            price=centre.get("price", 0),
            amenities=centre.get("amenities", []),
        )

        # workspace tab
        row = wid + 1
        def w(col_name, val):
            c = ws_col(col_name)
            if c:
                ws_tab.cell(row=row, column=c, value=val)
        w("workspace_identifier", wid)
        w("name", centre["building_name"])
        w("address", centre["address"])
        w("building_name", centre["name"])
        w("city_slug", "london")
        w("loc_coordinates", coords)
        w("mapurl", mapurl)
        w("about", about)
        w("spaceType", "COWORKING")
        w("products", "DEDICATED_OFFICE")
        w("workspaceBrand_slug", centre["brand_slug"])
        w("directions_connectivityDetails", centre.get("connectivity", ""))
        # Drive folder URL goes in image_folder_url — that's what myHQ's backend reads
        folder_url = centre.get("drive_folder_url") or centre.get("ext_image_folder_url") or ""
        if not skip_drive_links and folder_url:
            w("image_folder_url", folder_url)
        if centre.get("super_area"):
            w("super_area", centre["super_area"])
            w("carpet_area", centre["super_area"])
        if centre.get("total_seatings"):
            w("total_seatings", centre["total_seatings"])

        # dedicated_workspace tab
        def dw(col_name, val):
            try:
                c = dw_cols.index(col_name) + 1
                dw_tab.cell(row=row, column=c, value=val)
            except ValueError:
                pass
        dw("workspace_identifier", wid)
        dw("status", "DRAFT")
        dw("about", about)
        if not skip_drive_links and folder_url:
            dw("image_folder_url", folder_url)
        dw("spaceType", "BUSINESS_CENTRE")
        dw("workDays", "Monday to Sunday")
        dw("startTime", "08:30")
        dw("endTime", "23:59")
        dw("popularity_score", _get_space_popularity(centre))

        # dedicated_amenities tab
        for slug in centre.get("amenities", []):
            desc = AMENITY_DESC.get(slug, slug)
            da_tab.cell(row=da_row, column=1, value=wid)
            da_tab.cell(row=da_row, column=2, value=slug)
            da_tab.cell(row=da_row, column=3, value=desc)
            da_tab.cell(row=da_row, column=4, value="FREE")
            da_row += 1

        # dedicated_price_plans tab
        def dp(col_name, val):
            try:
                c = dp_cols.index(col_name) + 1
                dp_tab.cell(row=row, column=c, value=val)
            except ValueError:
                pass
        dp("workspace_identifier", wid)
        dp("unit", "SEAT")
        dp("paymentCycle", "MONTHLY")
        dp("seatType", "DEDICATED_DESKS")
        dp("amount", centre.get("price", 0))
        dp("rackPrice", centre.get("price", 0))
        dp("capacity", 1)
        dp_tab.cell(row=row, column=10, value=1)  # Unnamed: 9
        dp("inventoryCount", 1)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()

def generate_zip(centres, images_map):
    buf = io.BytesIO()
    provider = centres[0].get("building_name", "provider") if centres else "provider"
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for centre in centres:
            name = centre["name"]
            safe_name = re.sub(r'[<>:"/\\|?*]', "_", name)
            folder = f"{provider}/{safe_name}"
            imgs = images_map.get(str(centre["id"]), [])
            for idx, img_bytes in enumerate(imgs, 1):
                img_bytes = crop_to_3x2(img_bytes)
                zf.writestr(f"{folder}/{idx}.jpg", img_bytes)
    buf.seek(0)
    return buf.read()

# ── Google Drive helpers ─────────────────────────────────────────────────────
def get_drive_service(creds_dict):
    creds = Credentials(**creds_dict)
    if creds.expired and creds.refresh_token:
        creds.refresh(GoogleRequest())
    return build("drive", "v3", credentials=creds)

def _make_public(service, file_id):
    service.permissions().create(
        fileId=file_id,
        body={"role": "reader", "type": "anyone"},
    ).execute()

def create_drive_folder(service, name, parent_id=None):
    meta = {"name": name, "mimeType": "application/vnd.google-apps.folder"}
    if parent_id:
        meta["parents"] = [parent_id]
    f = service.files().create(body=meta, fields="id").execute()
    return f["id"]

def find_drive_folder(service, name, parent_id=None):
    """Return existing folder ID by name (None if not found)."""
    safe = name.replace("'", "\\'")
    q = f"name='{safe}' and mimeType='application/vnd.google-apps.folder' and trashed=false"
    if parent_id:
        q += f" and '{parent_id}' in parents"
    results = service.files().list(q=q, fields="files(id)", pageSize=1).execute()
    files = results.get("files", [])
    return files[0]["id"] if files else None

def make_folder_public(service, folder_id):
    _make_public(service, folder_id)
    return f"https://drive.google.com/drive/folders/{folder_id}?usp=share_link"

def upload_image_to_drive(service, folder_id, img_bytes, filename):
    media = MediaIoBaseUpload(io.BytesIO(img_bytes), mimetype="image/jpeg")
    meta = {"name": filename, "parents": [folder_id]}
    f = service.files().create(body=meta, media_body=media, fields="id").execute()
    # Each uploaded file must be individually made public so the admin can read it
    _make_public(service, f["id"])

def build_oauth_flow(state=None):
    client_config = {
        "web": {
            "client_id": os.environ.get("GOOGLE_CLIENT_ID", ""),
            "client_secret": os.environ.get("GOOGLE_CLIENT_SECRET", ""),
            "auth_uri": "https://accounts.google.com/o/oauth2/auth",
            "token_uri": "https://oauth2.googleapis.com/token",
            "redirect_uris": [os.environ.get("BASE_URL", "http://localhost:5000") + "/auth/callback"],
        }
    }
    flow = Flow.from_client_config(client_config, scopes=GOOGLE_SCOPES, state=state)
    flow.redirect_uri = client_config["web"]["redirect_uris"][0]
    return flow

# ── Session helpers ──────────────────────────────────────────────────────────
def get_sid():
    if "sid" not in session:
        session["sid"] = str(uuid.uuid4())
    return session["sid"]

def get_user_session():
    sid = get_sid()
    with SESSIONS_LOCK:
        if sid not in SESSIONS:
            SESSIONS[sid] = {"centres": [], "images_cache": {}, "drive_creds": None,
                             "provider_name": "", "generated_xlsx": None}
    return SESSIONS[sid]

# ── Routes ───────────────────────────────────────────────────────────────────
@app.route("/")
def index():
    return render_template("index.html",
                           google_available=GOOGLE_AVAILABLE,
                           google_configured=bool(os.environ.get("GOOGLE_CLIENT_ID")))

@app.route("/api/parse", methods=["POST"])
def api_parse():
    us = get_user_session()
    source_type = request.form.get("source_type", "sheet")
    provider_name = request.form.get("provider_name", "").strip() or "provider"
    brand_slug = request.form.get("brand_slug", "").strip().lower()
    image_folder = request.form.get("image_folder_url", "").strip()
    us["provider_name"] = provider_name
    us["brand_slug"] = brand_slug
    us["enrichment_done"] = True  # reset
    # Store source URL for about-text scraping
    src_url = request.form.get("sheet_url", "") or request.form.get("website_urls", "") or request.form.get("website_url", "")
    us["source_url"] = src_url.strip()

    # Optional credentials for password-protected pages
    page_username = request.form.get("page_username", "").strip()
    page_password = request.form.get("page_password", "").strip()
    page_auth = {"username": page_username, "password": page_password} if page_username or page_password else None

    csv_text = None
    xlsx_bytes = None
    err = None

    if source_type == "sheet":
        url = request.form.get("sheet_url", "").strip()
        if not url:
            return jsonify({"error": "No URL provided"}), 400

        url_type = detect_url_type(url)
        if url_type == "sharepoint":
            xlsx_bytes, err = fetch_sharepoint_excel(url, auth=page_auth)
            if err == "__needs_auth__":
                return jsonify({"needs_auth": True, "auth_url": url}), 200
            if err:
                return jsonify({
                    "error": err, "hint": "sharepoint", "switch_to_upload": True,
                }), 400
        elif url_type == "dropbox":
            xlsx_bytes, err = fetch_dropbox_file(url)
            if err:
                return jsonify({"error": err}), 400
        else:
            xlsx_bytes, err = parse_google_sheet(url)

    elif source_type == "file":
        f = request.files.get("file")
        if not f:
            return jsonify({"error": "No file uploaded"}), 400
        file_bytes = f.read()
        if f.filename.lower().endswith(".csv"):
            csv_text = file_bytes.decode("utf-8", errors="replace")
        else:
            xlsx_bytes = file_bytes

    elif source_type == "website":
        raw_urls_field = request.form.get("website_urls", "") or request.form.get("website_url", "")
        urls = [u.strip() for u in raw_urls_field.splitlines() if u.strip().startswith("http")]
        if not urls:
            return jsonify({"error": "No URL provided"}), 400

        def _build_centre(rc, idx):
            is_iwg = brand_slug in IWG_SLUGS or not brand_slug
            if is_iwg:
                building_name, centre_brand_slug = detect_brand(rc["name"])
                cdn_ref = get_cdn_ref(rc["name"])
            else:
                building_name = provider_name
                centre_brand_slug = brand_slug
                cdn_ref = None
            return {
                "id": idx,
                "name": rc["name"],
                "address": rc.get("address", ""),
                "building_name": building_name,
                "brand_slug": centre_brand_slug,
                "city_slug": "london",
                "lat": None,
                "lng": None,
                "about": "",
                "price": rc.get("price", 0),
                "amenities": rc.get("amenities") or ["wifi", "power-backup", "lan", "charging"],
                "connectivity": "",
                "ext_image_folder_url": image_folder,
                "cdn_ref": cdn_ref,
                "image_urls": rc.get("image_urls", []),
                "image_download_urls": rc.get("image_download_urls", []),
                "drive_folder_id": None,
                "drive_folder_url": None,
            }

        centres_out = []
        failed_urls = []
        all_detail_urls = []

        for url in urls:
            # ── Detect listing page vs detail page ────────────────────────────
            if is_listing_url(url) or len(urls) == 1:
                # Try listing scraper first — clicks Load more, returns sub-page links
                sub_urls, list_err = scrape_listing_page(url, auth=page_auth)
                if sub_urls:
                    all_detail_urls.extend(sub_urls)
                    continue  # handled as listing; detail pages will be scraped below
                # Not a listing (no sub-links found) — fall through to single-space scraper

            # ── Single space detail page ──────────────────────────────────────
            all_detail_urls.append(url)

        # Deduplicate while preserving order
        seen_urls = set()
        unique_detail_urls = []
        for u in all_detail_urls:
            if u not in seen_urls:
                seen_urls.add(u)
                unique_detail_urls.append(u)

        for url in unique_detail_urls:
            centre_data, err = scrape_single_space(url, auth=page_auth)
            if err == "__needs_auth__":
                return jsonify({"needs_auth": True, "auth_url": url}), 200
            if err or not centre_data:
                failed_urls.append(url)
                continue
            centres_out.append(_build_centre(centre_data, len(centres_out) + 1))

        if centres_out:
            us["centres"] = centres_out
            src_count = len(urls)
            detail_count = len(unique_detail_urls)
            space_count = len(centres_out)
            if detail_count > src_count:
                msg = (f"Found {detail_count} spaces across {src_count} listing page(s), "
                       f"scraped {space_count} successfully.")
            else:
                msg = f"Scraped {space_count} space(s) from {src_count} URL(s)."
            if failed_urls:
                msg += f" {len(failed_urls)} URL(s) could not be fetched."
            return jsonify({
                "centres": centres_out, "count": len(centres_out),
                "warning": True,
                "message": msg + " Review and fill in any missing details.",
            })

        return jsonify({
            "warning": True, "website_mode": True,
            "message": "Could not automatically extract data from the URL(s). Use the manual entry form or paste the content below.",
            "raw_text": "", "sub_pages": [],
        }), 200
    else:
        return jsonify({"error": "Unknown source type"}), 400

    if err:
        return jsonify({"error": err}), 400

    if xlsx_bytes:
        centres, parse_err = parse_xlsx_centres_direct(xlsx_bytes, provider_name, brand_slug)
    elif csv_text:
        centres, parse_err = parse_csv_to_centres(csv_text, provider_name, brand_slug)
    else:
        return jsonify({"error": "No data to parse"}), 400

    if parse_err:
        return jsonify({"error": parse_err}), 400

    if image_folder:
        for c in centres:
            c["ext_image_folder_url"] = image_folder

    us["centres"] = centres
    return jsonify({"centres": centres, "count": len(centres)})

@app.route("/api/centres", methods=["GET"])
def api_get_centres():
    us = get_user_session()
    return jsonify({"centres": us["centres"], "provider_name": us["provider_name"]})

@app.route("/api/centres", methods=["PUT"])
def api_update_centres():
    us = get_user_session()
    data = request.get_json()
    us["centres"] = data.get("centres", [])
    return jsonify({"ok": True})

@app.route("/api/centre/<int:cid>", methods=["PUT"])
def api_update_centre(cid):
    us = get_user_session()
    data = request.get_json()
    # Normalize Drive folder URL before saving
    if "ext_image_folder_url" in data and data["ext_image_folder_url"]:
        data["ext_image_folder_url"] = normalize_drive_folder_url(data["ext_image_folder_url"])
    for i, c in enumerate(us["centres"]):
        if c["id"] == cid:
            us["centres"][i].update(data)
            return jsonify({"ok": True, "centre": us["centres"][i]})
    return jsonify({"error": "Not found"}), 404

@app.route("/api/centre/add", methods=["POST"])
def api_add_centre():
    us = get_user_session()
    data = request.get_json()
    existing_ids = [c["id"] for c in us["centres"]]
    new_id = max(existing_ids) + 1 if existing_ids else 1
    centre = {
        "id": new_id,
        "name": data.get("name", ""),
        "address": data.get("address", ""),
        "building_name": data.get("building_name", "Regus"),
        "brand_slug": data.get("brand_slug", "regus"),
        "city_slug": "london",
        "lat": data.get("lat"),
        "lng": data.get("lng"),
        "about": data.get("about", ""),
        "price": data.get("price", 0),
        "amenities": data.get("amenities", ["wifi", "power-backup", "lan", "charging"]),
        "connectivity": data.get("connectivity", ""),
        "ext_image_folder_url": normalize_drive_folder_url(data.get("ext_image_folder_url", "")),
        "cdn_ref": data.get("cdn_ref"),
        "image_urls": [],
        "drive_folder_id": None,
        "drive_folder_url": None,
    }
    us["centres"].append(centre)
    return jsonify({"ok": True, "centre": centre})

@app.route("/api/centre/<int:cid>", methods=["DELETE"])
def api_delete_centre(cid):
    us = get_user_session()
    us["centres"] = [c for c in us["centres"] if c["id"] != cid]
    return jsonify({"ok": True})

@app.route("/api/images/<int:cid>", methods=["GET"])
def api_get_images(cid):
    us = get_user_session()
    centre = next((c for c in us["centres"] if c["id"] == cid), None)
    if not centre:
        return jsonify({"error": "Not found"}), 404

    cache_key = str(cid)
    if cache_key in us["images_cache"]:
        return jsonify({"urls": us["images_cache"][cache_key]})

    # Use image URLs already extracted from the sheet first (filtered to space images only)
    existing = _filter_space_images(centre.get("image_urls") or [])
    if existing:
        centre["image_urls"] = existing
        us["images_cache"][cache_key] = existing
        return jsonify({"urls": existing, "cdn_ref": centre.get("cdn_ref")})

    urls = []
    cdn_ref = centre.get("cdn_ref")
    if cdn_ref:
        urls = _filter_space_images(fetch_cdn_image_urls(cdn_ref))

    # No images yet — use fallback chain (Drive folder → brand website → HubbleHQ)
    if not urls:
        drive_svc = None
        if GOOGLE_AVAILABLE and us.get("drive_creds"):
            try:
                drive_svc = get_drive_service(us["drive_creds"])
            except Exception:
                pass
        urls = fetch_fallback_images(centre["name"], centre.get("brand_slug", ""), centre.get("ext_image_folder_url", ""), drive_service=drive_svc)

    us["images_cache"][cache_key] = urls
    centre["image_urls"] = urls
    source = "hubblehq" if urls and not cdn_ref and not centre.get("ext_image_folder_url") else None
    return jsonify({"urls": urls, "cdn_ref": cdn_ref, "image_source": source})

@app.route("/api/enrich/<int:cid>", methods=["POST"])
def api_enrich_centre(cid):
    """Enrich a single centre with geocoding, TfL connectivity, and about text."""
    us = get_user_session()
    centre = next((c for c in us["centres"] if c["id"] == cid), None)
    if not centre:
        return jsonify({"error": "Not found"}), 404

    changed = {}

    cur_addr = centre.get("address", "")
    needs_geocode = not centre.get("lat") or not centre.get("lng")
    needs_addr = _address_looks_like_building(centre["name"], cur_addr)

    if needs_geocode or needs_addr:
        lat, lng, resolved_addr = geocode_address(centre["name"], cur_addr, brand=centre.get("brand_slug", ""))
        if lat and lng:
            centre["lat"] = lat
            centre["lng"] = lng
            changed["lat"] = lat
            changed["lng"] = lng
        # Always update address when it looked like a building name and we got a better one
        if resolved_addr and needs_addr and resolved_addr.strip() != cur_addr.strip():
            centre["address"] = resolved_addr
            changed["address"] = resolved_addr
        elif resolved_addr and not cur_addr:
            centre["address"] = resolved_addr
            changed["address"] = resolved_addr

    lat, lng = centre.get("lat"), centre.get("lng")

    # Build mapurl
    if lat and lng and not centre.get("mapurl"):
        n = centre["name"].replace(" ", "+")
        centre["mapurl"] = f"https://www.google.com/maps/place/{n}/@{lat},{lng},17z"
        changed["mapurl"] = centre["mapurl"]

    # TfL connectivity
    if lat and lng and not centre.get("connectivity"):
        conn = get_tfl_connectivity(lat, lng)
        if conn:
            centre["connectivity"] = conn
            changed["connectivity"] = conn

    # About text
    if not centre.get("about"):
        provider_url = us.get("source_url", "")
        about = fetch_about_text(centre["name"], centre.get("address", ""),
                                 us.get("provider_name", ""), provider_url,
                                 centre.get("brand_slug", ""))
        if not about:
            about = generate_about_text(
                centre["name"], centre.get("address", ""),
                brand_slug=centre.get("brand_slug", ""),
                connectivity=centre.get("connectivity", ""),
                price=centre.get("price", 0),
                amenities=centre.get("amenities", []),
            )
        if about:
            centre["about"] = about
            changed["about"] = about

    # Hubble amenity enrichment — if only baseline amenities, enrich from Hubble CSV
    current_slugs = set(centre.get("amenities") or [])
    if current_slugs <= _HUBBLE_BASELINE or not current_slugs:
        hubble_slugs = lookup_hubble_amenities(centre["name"], centre.get("brand_slug", ""))
        if hubble_slugs:
            merged = (current_slugs | set(hubble_slugs)) - PARENT_SLUGS - DEDICATED_UNSUPPORTED_SLUGS
            enriched = [slug for slug, _ in APPROVED_AMENITIES if slug in merged]
            centre["amenities"] = enriched
            changed["amenities"] = enriched

    # Pre-fetch images if none exist yet (no CDN ref, no sheet URLs, no zip uploads)
    has_images = (centre.get("cdn_ref") or
                  _filter_space_images(centre.get("image_urls") or []) or
                  centre.get("_zip_images"))
    if not has_images:
        drive_svc = None
        if GOOGLE_AVAILABLE and us.get("drive_creds"):
            try:
                drive_svc = get_drive_service(us["drive_creds"])
            except Exception:
                pass
        imgs = fetch_fallback_images(centre["name"], centre.get("brand_slug", ""), centre.get("ext_image_folder_url", ""), drive_service=drive_svc)
        if imgs:
            centre["image_urls"] = imgs
            us["images_cache"][str(centre["id"])] = imgs
            changed["image_urls"] = imgs

    return jsonify({"ok": True, "changed": changed, "centre": centre})

@app.route("/api/enrich-all", methods=["POST"])
def api_enrich_all():
    """Kick off background enrichment for all centres missing geocoding/connectivity."""
    us = get_user_session()
    centres = us["centres"]

    # Build Drive service once for the whole batch if credentials exist
    _drive_svc = None
    if GOOGLE_AVAILABLE and us.get("drive_creds"):
        try:
            _drive_svc = get_drive_service(us["drive_creds"])
        except Exception:
            pass

    def _run():
        for c in centres:
            try:
                cur_addr = c.get("address", "")
                needs_geocode = not c.get("lat") or not c.get("lng")
                needs_addr = _address_looks_like_building(c["name"], cur_addr)
                if needs_geocode or needs_addr:
                    lat, lng, resolved_addr = geocode_address(c["name"], cur_addr, brand=c.get("brand_slug", ""))
                    if lat and lng:
                        c["lat"] = lat
                        c["lng"] = lng
                    if resolved_addr and needs_addr and resolved_addr.strip() != cur_addr.strip():
                        c["address"] = resolved_addr
                    elif resolved_addr and not cur_addr:
                        c["address"] = resolved_addr
                    time.sleep(1.1)  # Nominatim rate limit: 1 req/sec

                lat, lng = c.get("lat"), c.get("lng")
                if lat and lng:
                    if not c.get("mapurl"):
                        n = c["name"].replace(" ", "+")
                        c["mapurl"] = f"https://www.google.com/maps/place/{n}/@{lat},{lng},17z"
                    if not c.get("connectivity"):
                        conn = get_tfl_connectivity(lat, lng)
                        if conn:
                            c["connectivity"] = conn
                        time.sleep(0.3)
            except Exception:
                pass

            # About text — always runs even if geocoding/TfL failed above
            try:
                if not c.get("about"):
                    provider_url = us.get("source_url", "")
                    about = fetch_about_text(c["name"], c.get("address", ""),
                                             us.get("provider_name", ""), provider_url,
                                             c.get("brand_slug", ""))
                    if not about:
                        about = generate_about_text(
                            c["name"], c.get("address", ""),
                            brand_slug=c.get("brand_slug", ""),
                            connectivity=c.get("connectivity", ""),
                            price=c.get("price", 0),
                            amenities=c.get("amenities", []),
                        )
                    if about:
                        c["about"] = about
            except Exception:
                pass

            # Hubble amenity enrichment — fills in baseline-only amenity sets
            try:
                current_slugs = set(c.get("amenities") or [])
                if current_slugs <= _HUBBLE_BASELINE or not current_slugs:
                    hubble_slugs = lookup_hubble_amenities(c["name"], c.get("brand_slug", ""))
                    if hubble_slugs:
                        merged = (current_slugs | set(hubble_slugs)) - PARENT_SLUGS - DEDICATED_UNSUPPORTED_SLUGS
                        c["amenities"] = [slug for slug, _ in APPROVED_AMENITIES if slug in merged]
            except Exception:
                pass

            # Pre-fetch images — always runs independently
            try:
                has_images = (c.get("cdn_ref") or
                              _filter_space_images(c.get("image_urls") or []) or
                              c.get("_zip_images"))
                if not has_images:
                    imgs = fetch_fallback_images(c["name"], c.get("brand_slug", ""), c.get("ext_image_folder_url", ""), drive_service=_drive_svc)
                    if imgs:
                        c["image_urls"] = imgs
                        us["images_cache"][str(c["id"])] = imgs
            except Exception:
                pass

        us["enrichment_done"] = True

    us["enrichment_done"] = False
    t = threading.Thread(target=_run, daemon=True)
    t.start()
    return jsonify({"ok": True, "total": len(centres)})

@app.route("/api/enrich-status", methods=["GET"])
def api_enrich_status():
    us = get_user_session()
    centres = us["centres"]
    enriched = sum(1 for c in centres if c.get("lat") and c.get("connectivity"))
    return jsonify({
        "done": us.get("enrichment_done", True),
        "enriched": enriched,
        "total": len(centres),
    })

@app.route("/api/upload-centre-images", methods=["POST"])
def api_upload_centre_images():
    """Upload image files directly for a single centre."""
    import base64
    us = get_user_session()
    cid = int(request.form.get("cid", 0))
    centre = next((c for c in us["centres"] if c["id"] == cid), None)
    if not centre:
        return jsonify({"error": "Centre not found"}), 404
    files = request.files.getlist("images")
    if not files:
        return jsonify({"error": "No images provided"}), 400
    imgs_b64 = [base64.b64encode(f.read()).decode() for f in files if f.filename]
    centre["_zip_images"] = imgs_b64
    centre["image_urls"] = [f"zip-upload:{cid}:{i}" for i in range(len(imgs_b64))]
    us["images_cache"].pop(str(cid), None)
    return jsonify({"ok": True, "count": len(imgs_b64), "image_urls": centre["image_urls"]})

@app.route("/api/set-image-links", methods=["POST"])
def api_set_image_links():
    """
    Accept a list of {centre, url} pairs and append the URLs to matching centres.
    Centre names are fuzzy-matched. Mode 'replace' clears existing image_urls first.
    """
    import difflib
    us = get_user_session()
    centres = us["centres"]
    if not centres:
        return jsonify({"error": "No centres loaded"}), 400

    data = request.get_json(force=True) or {}
    links = data.get("links", [])   # [{centre: str, url: str}, ...]
    mode = data.get("mode", "append")  # "append" | "replace"

    if not links:
        return jsonify({"error": "No links provided"}), 400

    centre_names = [c["name"] for c in centres]
    results = []   # [{centre_name, matched_to, url, ok}]
    matched_ids = set()

    # Group urls by matched centre
    centre_url_map = {}  # centre id -> list of urls
    for item in links:
        raw_name = (item.get("centre") or "").strip()
        url = (item.get("url") or "").strip()
        if not raw_name or not url:
            results.append({"centre": raw_name, "url": url, "ok": False, "reason": "empty"})
            continue
        if not url.startswith("http"):
            results.append({"centre": raw_name, "url": url, "ok": False, "reason": "invalid url"})
            continue

        matches = difflib.get_close_matches(raw_name, centre_names, n=1, cutoff=0.45)
        if not matches:
            results.append({"centre": raw_name, "url": url, "ok": False, "reason": "no match"})
            continue

        matched_name = matches[0]
        centre = next(c for c in centres if c["name"] == matched_name)
        cid = centre["id"]
        centre_url_map.setdefault(cid, []).append(url)
        matched_ids.add(cid)
        results.append({"centre": raw_name, "url": url, "ok": True, "matched_to": matched_name})

    for cid, urls in centre_url_map.items():
        centre = next(c for c in centres if c["id"] == cid)
        if mode == "replace":
            centre["image_urls"] = urls
            centre.pop("_zip_images", None)
        else:
            existing = centre.get("image_urls") or []
            centre["image_urls"] = list(dict.fromkeys(existing + urls))
        us["images_cache"].pop(str(cid), None)

    return jsonify({"ok": True, "results": results, "centres_updated": len(matched_ids)})

@app.route("/api/upload-image-zip", methods=["POST"])
def api_upload_image_zip():
    """Upload a ZIP of brand image folders. Match folders to centres by name."""
    us = get_user_session()
    centres = us["centres"]
    if not centres:
        return jsonify({"error": "No centres loaded — parse data first"}), 400

    f = request.files.get("zip_file")
    if not f:
        return jsonify({"error": "No file uploaded"}), 400

    try:
        zf = zipfile.ZipFile(io.BytesIO(f.read()))
    except Exception:
        return jsonify({"error": "Could not read ZIP file"}), 400

    # Build folder → images map from ZIP
    # Structure: [BrandFolder/]SpaceName/1.jpg etc  OR  SpaceName/img.jpg
    folder_images = {}  # folder_name → [zip_path, ...]
    for name in zf.namelist():
        parts = [p for p in name.replace("\\", "/").split("/") if p]
        if len(parts) < 2:
            continue
        filename = parts[-1].lower()
        ext = filename.split(".")[-1]
        if ext not in ("jpg", "jpeg", "png", "webp", "gif"):
            continue
        # Skip floorplan files
        if _is_floorplan_url(filename):
            continue
        folder = parts[-2] if len(parts) >= 2 else parts[0]
        folder_images.setdefault(folder, []).append(name)

    def _fuzzy_score(a, b):
        a, b = a.lower().strip(), b.lower().strip()
        if a == b:
            return 1.0
        if a in b or b in a:
            return 0.85
        # Word overlap
        wa, wb = set(a.split()), set(b.split())
        if not wa or not wb:
            return 0
        return len(wa & wb) / max(len(wa), len(wb))

    matched = 0
    results = []
    for centre in centres:
        if centre.get("image_urls"):
            continue  # already has images
        best_folder = None
        best_score = 0
        for folder in folder_images:
            s = _fuzzy_score(centre["name"], folder)
            if s > best_score:
                best_score = s
                best_folder = folder
        if best_folder and best_score >= 0.6:
            # Load image bytes from ZIP, store them in session
            img_data = []
            for zpath in sorted(folder_images[best_folder])[:20]:
                try:
                    img_bytes = zf.read(zpath)
                    if img_bytes:
                        img_data.append(img_bytes)
                except Exception:
                    pass
            if img_data:
                # Store as base64 in session for later use in ZIP generation
                import base64
                centre["_zip_images"] = [base64.b64encode(b).decode() for b in img_data]
                # Build placeholder image_urls so the panel shows them
                centre["image_urls"] = [f"zip-upload:{centre['id']}:{i}" for i in range(len(img_data))]
                us["images_cache"].pop(str(centre["id"]), None)
                matched += 1
                results.append({"centre": centre["name"], "folder": best_folder, "images": len(img_data)})

    return jsonify({"ok": True, "matched": matched, "total": len(centres), "results": results})

@app.route("/api/zip-image/<int:cid>/<int:idx>", methods=["GET"])
def api_zip_image(cid, idx):
    """Serve a locally-uploaded ZIP image for display."""
    us = get_user_session()
    centre = next((c for c in us["centres"] if c["id"] == cid), None)
    if not centre:
        return "", 404
    imgs = centre.get("_zip_images", [])
    if idx >= len(imgs):
        return "", 404
    import base64
    img_bytes = base64.b64decode(imgs[idx])
    return send_file(io.BytesIO(img_bytes), mimetype="image/jpeg")

@app.route("/api/check-folder-url", methods=["GET"])
def api_check_folder_url():
    """Return status info for a folder URL so the UI can show the right warning."""
    url = request.args.get("url", "").strip()
    if not url:
        return jsonify({"type": "empty"})
    if is_sharepoint_url(url):
        return jsonify({
            "type": "sharepoint",
            "message": "SharePoint links require Microsoft authentication and cannot be auto-fetched. Please upload images manually or ask the brand to share via Google Drive."
        })
    if "drive.google.com" in url:
        clean = normalize_drive_folder_url(url)
        return jsonify({"type": "drive", "clean_url": clean, "was_dirty": clean != url})
    return jsonify({"type": "other"})


@app.route("/api/proxy-image", methods=["GET"])
def api_proxy_image():
    """Proxy an external image URL through Flask so browsers can display it without CORS/redirect issues."""
    url = request.args.get("url", "")
    if not url or not url.startswith("http"):
        return "", 400
    data = download_image_bytes(url)
    if not data:
        return "", 404
    # Detect content type from magic bytes
    if data[:4] in (b'\x89PNG',):
        ct = "image/png"
    elif data[:4] == b'RIFF':
        ct = "image/webp"
    else:
        ct = "image/jpeg"
    return send_file(io.BytesIO(data), mimetype=ct)


@app.route("/api/generate-xlsx", methods=["POST"])
def api_generate_xlsx():
    us = get_user_session()
    centres = us["centres"]
    if not centres:
        return jsonify({"error": "No centres to export"}), 400

    body = request.get_json(silent=True) or {}
    skip_drive_links = bool(body.get("skip_drive_links", False))

    batches = [centres[i:i+20] for i in range(0, len(centres), 20)]
    files = []
    provider = us.get("provider_name", "provider").lower().replace(" ", "-")

    for bi, batch in enumerate(batches):
        reindexed = []
        for ji, c in enumerate(batch):
            cc = copy.deepcopy(c)
            cc["id"] = ji + 1
            reindexed.append(cc)
        xlsx_bytes = generate_xlsx(reindexed, provider, skip_drive_links=skip_drive_links)
        suffix = "-no-links" if skip_drive_links else ""
        fname = f"{provider}{suffix}-{bi+1}.xlsx" if len(batches) > 1 else f"{provider}{suffix}.xlsx"
        files.append({"name": fname, "b64": __import__("base64").b64encode(xlsx_bytes).decode()})

    us["generated_files"] = files
    return jsonify({"files": [{"name": f["name"]} for f in files], "batches": len(batches)})

@app.route("/api/download/xlsx/<int:idx>", methods=["GET"])
def api_download_xlsx(idx):
    us = get_user_session()
    files = us.get("generated_files", [])
    if idx >= len(files):
        return jsonify({"error": "Not found"}), 404
    f = files[idx]
    import base64
    data = base64.b64decode(f["b64"])
    return send_file(io.BytesIO(data), as_attachment=True,
                     download_name=f["name"],
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/api/generate-zip", methods=["POST"])
def api_generate_zip():
    us = get_user_session()
    centres = us["centres"]
    if not centres:
        return jsonify({"error": "No centres"}), 400

    import base64
    images_map = {}
    for c in centres:
        imgs = []
        # Use locally uploaded images first
        if c.get("_zip_images"):
            imgs = [base64.b64decode(b) for b in c["_zip_images"]]
        elif c.get("cdn_ref"):
            urls = fetch_cdn_image_urls(c["cdn_ref"], max_imgs=10)
            for url in urls:
                img = download_image_bytes(url)
                if img:
                    imgs.append(img)
        elif c.get("image_urls"):
            for url in c["image_urls"][:10]:
                if url.startswith("http") or url.startswith("/api/"):
                    img = download_image_bytes(url)
                    if img:
                        imgs.append(img)
        # No brand images — fall back to HubbleHQ
        if not imgs:
            for url in fetch_fallback_images(c["name"], c.get("brand_slug", ""), c.get("ext_image_folder_url", "")):
                img = download_image_bytes(url)
                if img:
                    imgs.append(img)
        images_map[str(c["id"])] = imgs

    zip_bytes = generate_zip(centres, images_map)
    provider = us.get("provider_name", "provider").lower().replace(" ", "-")
    us["generated_zip"] = zip_bytes
    return jsonify({"ok": True, "size_kb": len(zip_bytes) // 1024})

@app.route("/api/download/zip", methods=["GET"])
def api_download_zip():
    us = get_user_session()
    z = us.get("generated_zip")
    if not z:
        return jsonify({"error": "No ZIP generated yet"}), 404
    provider = us.get("provider_name", "provider").lower().replace(" ", "-")
    return send_file(io.BytesIO(z), as_attachment=True,
                     download_name=f"{provider}-images.zip",
                     mimetype="application/zip")

# ── Google OAuth ─────────────────────────────────────────────────────────────
# We bypass google_auth_oauthlib's Flow entirely for the auth URL and token
# exchange so that PKCE is never added. PKCE is optional for confidential
# server-side clients (those with a client_secret) and newer library versions
# add it automatically, causing "Missing code verifier" errors when the
# verifier can't be threaded through the redirect round-trip.

def _oauth_redirect_uri():
    return os.environ.get("BASE_URL", "http://localhost:5000") + "/auth/callback"

@app.route("/auth/google")
def auth_google():
    if not GOOGLE_AVAILABLE or not os.environ.get("GOOGLE_CLIENT_ID"):
        return "Google OAuth not configured", 400
    from urllib.parse import urlencode
    sid = get_sid()
    params = {
        "client_id": os.environ.get("GOOGLE_CLIENT_ID"),
        "redirect_uri": _oauth_redirect_uri(),
        "response_type": "code",
        "scope": " ".join(GOOGLE_SCOPES),
        "state": sid,
        "access_type": "offline",
        "prompt": "consent",
    }
    auth_url = "https://accounts.google.com/o/oauth2/auth?" + urlencode(params)
    return redirect(auth_url)

@app.route("/auth/callback")
def auth_callback():
    if not GOOGLE_AVAILABLE:
        return "Google OAuth not available", 400
    state = request.args.get("state")
    code = request.args.get("code")
    error = request.args.get("error")
    if error:
        return f"OAuth error: {error}", 400
    if not code:
        return "No authorisation code returned", 400

    # Exchange code for tokens directly — no PKCE, no library magic
    r = requests.post("https://oauth2.googleapis.com/token", data={
        "code": code,
        "client_id": os.environ.get("GOOGLE_CLIENT_ID"),
        "client_secret": os.environ.get("GOOGLE_CLIENT_SECRET"),
        "redirect_uri": _oauth_redirect_uri(),
        "grant_type": "authorization_code",
    }, timeout=15)
    token_data = r.json()
    if "error" in token_data:
        return f"Token exchange failed: {token_data.get('error_description', token_data['error'])}", 400

    creds_dict = {
        "token": token_data.get("access_token"),
        "refresh_token": token_data.get("refresh_token"),
        "token_uri": "https://oauth2.googleapis.com/token",
        "client_id": os.environ.get("GOOGLE_CLIENT_ID"),
        "client_secret": os.environ.get("GOOGLE_CLIENT_SECRET"),
        "scopes": GOOGLE_SCOPES,
    }
    # populate-sheet flow
    if state == "__populate_sheet__":
        ok, result = _do_populate_sheet(creds_dict)
        if ok:
            return (f"<html><body style='font-family:sans-serif;padding:40px;max-width:600px'>"
                    f"<h2 style='color:#0D9173'>Sheet populated ✓</h2>"
                    f"<p>All 4 tabs have been written to the onboarding instruction sheet.</p>"
                    f"<p><a href='{result}' target='_blank' style='color:#1E52CC'>"
                    f"Open Google Sheet →</a></p>"
                    f"<p style='margin-top:32px'><a href='/'>← Back to tool</a></p>"
                    f"</body></html>")
        else:
            return (f"<html><body style='font-family:sans-serif;padding:40px'>"
                    f"<h2 style='color:#C44819'>Population failed</h2>"
                    f"<pre style='background:#f5f5f5;padding:16px;overflow:auto'>{result}</pre>"
                    f"<p><a href='/'>← Back to tool</a></p>"
                    f"</body></html>"), 500

    with SESSIONS_LOCK:
        if state in SESSIONS:
            SESSIONS[state]["drive_creds"] = creds_dict
    return redirect("/?drive_connected=1")

@app.route("/api/drive/status", methods=["GET"])
def api_drive_status():
    us = get_user_session()
    creds = us.get("drive_creds")
    email = None
    if creds and GOOGLE_AVAILABLE:
        try:
            svc = get_drive_service(creds)
            about = svc.about().get(fields="user").execute()
            email = about.get("user", {}).get("emailAddress", "")
        except Exception:
            pass
    return jsonify({
        "connected": creds is not None,
        "available": GOOGLE_AVAILABLE,
        "configured": bool(os.environ.get("GOOGLE_CLIENT_ID")),
        "email": email,
        "is_myhq_account": (email == "contact@myhq.in") if email else None,
    })

def _run_create_folders(us, creds):
    """Background worker: find-or-create Drive folders and upload images."""
    prog = us["drive_progress"]
    try:
        service = get_drive_service(creds)
        provider = us.get("provider_name", "provider")
        centres = us["centres"]
        total = len(centres)

        # Find or create brand folder
        prog.update({"step": f'Looking for existing brand folder "{provider}"...', "completed": 0, "total": total})
        brand_folder_id = find_drive_folder(service, provider)
        if brand_folder_id:
            prog["step"] = f'Reusing existing brand folder "{provider}"'
        else:
            prog["step"] = f'Creating brand folder "{provider}"...'
            brand_folder_id = create_drive_folder(service, provider)
            make_folder_public(service, brand_folder_id)

        results = []
        for i, centre in enumerate(centres):
            name = centre["name"]
            safe_name = re.sub(r'[<>:"/\\|?*]', "_", name)
            prog["completed"] = i

            # Reuse existing per-centre folder if already created
            if centre.get("drive_folder_url") and centre.get("drive_folder_id"):
                prog["step"] = f"Reusing existing folder for {name}"
                results.append({"id": centre["id"], "name": name,
                                "drive_folder_url": centre["drive_folder_url"]})
                continue

            # Check Drive for an existing folder with this name
            prog["step"] = f"Checking Drive for existing folder: {name}..."
            space_folder_id = find_drive_folder(service, safe_name, brand_folder_id)
            if space_folder_id:
                prog["step"] = f"Reusing existing folder for {name}"
                folder_url = f"https://drive.google.com/drive/folders/{space_folder_id}?usp=share_link"
            else:
                prog["step"] = f"Creating folder for {name}..."
                space_folder_id = create_drive_folder(service, safe_name, brand_folder_id)
                folder_url = make_folder_public(service, space_folder_id)

            centre["drive_folder_id"] = space_folder_id
            centre["drive_folder_url"] = folder_url

            # Upload images (skip if folder already had content)
            image_urls = _filter_space_images(centre.get("image_urls") or [])
            cdn_ref = centre.get("cdn_ref")
            if not image_urls and cdn_ref:
                image_urls = _filter_space_images(fetch_cdn_image_urls(cdn_ref, max_imgs=10))
            # No brand images — try HubbleHQ
            if not image_urls:
                prog["step"] = f"Fetching images from HubbleHQ for {name}..."
                image_urls = fetch_fallback_images(centre["name"], centre.get("brand_slug", ""), centre.get("ext_image_folder_url", ""))

            for idx, url in enumerate(image_urls[:10], 1):
                prog["step"] = f"Uploading image {idx}/{min(len(image_urls),10)} for {name}..."
                img = download_image_bytes(url)
                if img:
                    img = crop_to_3x2(img)
                    upload_image_to_drive(service, space_folder_id, img, f"{idx}.jpg")

            results.append({"id": centre["id"], "name": name, "drive_folder_url": folder_url})

        prog.update({"done": True, "step": "Done", "completed": total,
                     "brand_folder_id": brand_folder_id, "centres": results})
    except Exception as e:
        prog.update({"done": True, "error": str(e), "step": f"Error: {e}"})

@app.route("/api/drive/create-folders", methods=["POST"])
def api_create_folders():
    if not GOOGLE_AVAILABLE:
        return jsonify({"error": "Google Drive not available"}), 400
    us = get_user_session()
    creds = us.get("drive_creds")
    if not creds:
        return jsonify({"error": "Not connected to Google Drive"}), 401
    if us.get("drive_progress", {}).get("running"):
        return jsonify({"error": "Already running"}), 409

    us["drive_progress"] = {"running": True, "done": False, "step": "Starting…",
                            "completed": 0, "total": len(us.get("centres", []))}
    threading.Thread(target=_run_create_folders, args=(us, creds), daemon=True).start()
    return jsonify({"started": True})

@app.route("/api/drive/progress", methods=["GET"])
def api_drive_progress():
    us = get_user_session()
    prog = us.get("drive_progress", {"done": False, "step": "", "completed": 0, "total": 0})
    return jsonify(prog)

@app.route("/api/iwg-centres", methods=["GET"])
def api_iwg_centres():
    return jsonify({"centres": [{"ref": ref, "name": name} for ref, name in IWG_CENTRES]})

@app.route("/api/amenities", methods=["GET"])
def api_amenities():
    return jsonify({"amenities": [{"slug": s, "desc": d} for s, d in APPROVED_AMENITIES]})

# ── Library routes ─────────────────────────────────────────────────────────
@app.route("/api/library/import-sheet", methods=["POST"])
def api_library_import_sheet():
    """Parse an existing onboarding XLSX and save its workspace tab rows to the library."""
    file = request.files.get("file")
    provider = request.form.get("provider_name", "").strip()
    brand_slug = request.form.get("brand_slug", "").strip()
    if not file or not provider:
        return jsonify({"error": "File and brand name required"}), 400
    try:
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(file.read()), read_only=True, data_only=True)
        if "workspace" not in wb.sheetnames:
            return jsonify({"error": "No 'workspace' tab found in this file"}), 400
        ws = wb["workspace"]
        rows = list(ws.iter_rows(min_row=1, values_only=True))
        if not rows:
            return jsonify({"error": "Worksheet is empty"}), 400
        headers = [str(h).strip() if h else "" for h in rows[0]]
        def col(name):
            try: return headers.index(name)
            except ValueError: return None
        ci = {k: col(k) for k in ["name","address","building_name","loc_coordinates",
                                    "about","workspaceBrand_slug","image_folder_url","ext_image_folder_url"]}
        saved = 0
        with sqlite3.connect(DB_PATH) as conn:
            for row in rows[1:]:
                name = row[ci["name"]] if ci["name"] is not None else None
                if not name:
                    continue
                address = row[ci["address"]] if ci["address"] is not None else ""
                building = row[ci["building_name"]] if ci["building_name"] is not None else ""
                coords = row[ci["loc_coordinates"]] if ci["loc_coordinates"] is not None else ""
                # Prefer image_folder_url (new export), fall back to ext_image_folder_url (old exports)
                drive_url = (row[ci["image_folder_url"]] if ci["image_folder_url"] is not None else None) \
                            or (row[ci["ext_image_folder_url"]] if ci["ext_image_folder_url"] is not None else "") \
                            or ""
                slug = row[ci["workspaceBrand_slug"]] if ci["workspaceBrand_slug"] is not None else brand_slug
                lat = lng = None
                if coords and ";" in str(coords):
                    parts = str(coords).split(";")
                    try: lng, lat = float(parts[0]), float(parts[1])
                    except Exception: pass
                existing = conn.execute(
                    "SELECT id FROM library WHERE name=? AND address=?", (str(name), str(address or ""))
                ).fetchone()
                if existing:
                    conn.execute("""UPDATE library SET brand_slug=?, building_name=?, lat=?, lng=?,
                        drive_folder_url=?, provider_name=?, added_at=datetime('now') WHERE id=?""",
                        (slug or brand_slug, str(building or ""), lat, lng,
                         str(drive_url or ""), provider, existing[0]))
                else:
                    conn.execute("""INSERT INTO library (name, address, brand_slug, building_name,
                        lat, lng, drive_folder_url, provider_name, image_urls)
                        VALUES (?,?,?,?,?,?,?,?,?)""",
                        (str(name), str(address or ""), slug or brand_slug, str(building or ""),
                         lat, lng, str(drive_url or ""), provider, "[]"))
                saved += 1
            conn.commit()
        return jsonify({"ok": True, "saved": saved})
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/library/download-inventory", methods=["GET"])
def api_library_download_inventory():
    """Download all library centres as a CSV grouped by brand."""
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        rows = conn.execute(
            "SELECT * FROM library ORDER BY provider_name, name"
        ).fetchall()
    import csv
    buf = io.StringIO()
    writer = csv.writer(buf)
    writer.writerow(["Brand", "Brand Slug", "Centre Name", "Address", "Building Name",
                     "Lat", "Lng", "Drive Folder URL", "Added At"])
    for r in rows:
        writer.writerow([r["provider_name"], r["brand_slug"], r["name"], r["address"],
                         r["building_name"], r["lat"], r["lng"],
                         r["drive_folder_url"], r["added_at"]])
    buf.seek(0)
    return send_file(
        io.BytesIO(buf.getvalue().encode("utf-8")),
        mimetype="text/csv",
        as_attachment=True,
        download_name="myhq_combined_inventory.csv"
    )

@app.route("/api/library/save", methods=["POST"])
def api_library_save():
    us = get_user_session()
    source_url = request.get_json().get("source_url", "")
    centres = us.get("centres", [])
    if not centres:
        return jsonify({"error": "No centres in session"}), 400
    provider = us.get("provider_name", "")
    with sqlite3.connect(DB_PATH) as conn:
        for c in centres:
            # Check if already in library (by name + address)
            existing = conn.execute(
                "SELECT id FROM library WHERE name=? AND address=?",
                (c["name"], c.get("address",""))
            ).fetchone()
            if existing:
                conn.execute("""
                    UPDATE library SET brand_slug=?, building_name=?, price=?, lat=?, lng=?,
                    source_url=?, image_urls=?, drive_folder_url=?, provider_name=?, added_at=datetime('now')
                    WHERE id=?
                """, (c.get("brand_slug"), c.get("building_name"), c.get("price"),
                      c.get("lat"), c.get("lng"), source_url,
                      json.dumps(c.get("image_urls", [])),
                      c.get("drive_folder_url",""), provider, existing[0]))
            else:
                conn.execute("""
                    INSERT INTO library (name, address, brand_slug, building_name, price, lat, lng,
                    source_url, image_urls, drive_folder_url, provider_name)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?)
                """, (c["name"], c.get("address",""), c.get("brand_slug"),
                      c.get("building_name"), c.get("price"), c.get("lat"), c.get("lng"),
                      source_url, json.dumps(c.get("image_urls",[])),
                      c.get("drive_folder_url",""), provider))
        conn.commit()
    return jsonify({"ok": True, "saved": len(centres)})

@app.route("/api/library", methods=["GET"])
def api_library_get():
    q = request.args.get("q", "").strip()
    provider = request.args.get("provider", "").strip()
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        where = []
        params = []
        if q:
            where.append("(name LIKE ? OR address LIKE ?)")
            params += [f"%{q}%", f"%{q}%"]
        if provider:
            where.append("provider_name LIKE ?")
            params.append(f"%{provider}%")
        sql = "SELECT * FROM library" + (" WHERE " + " AND ".join(where) if where else "") + " ORDER BY added_at DESC LIMIT 200"
        rows = conn.execute(sql, params).fetchall()
    results = []
    for r in rows:
        d = dict(r)
        try:
            d["image_urls"] = json.loads(d.get("image_urls") or "[]")
        except Exception:
            d["image_urls"] = []
        results.append(d)
    return jsonify({"entries": results, "count": len(results)})

@app.route("/api/library/<int:entry_id>", methods=["DELETE"])
def api_library_delete(entry_id):
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("DELETE FROM library WHERE id=?", (entry_id,))
        conn.commit()
    return jsonify({"ok": True})

@app.route("/api/library/providers", methods=["GET"])
def api_library_providers():
    with sqlite3.connect(DB_PATH) as conn:
        rows = conn.execute("SELECT DISTINCT provider_name FROM library WHERE provider_name != '' ORDER BY provider_name").fetchall()
    return jsonify({"providers": [r[0] for r in rows]})

# ── Populate instruction sheet ───────────────────────────────────────────────
SHEET_ID_ONBOARDING = "1RNi300EaxBqT6PoA-MVXstMyXP2cHL0y1ahI6TS85nc"
_SHEETS_SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

def _build_sheets_flow(state=None):
    cfg = {
        "web": {
            "client_id": os.environ.get("GOOGLE_CLIENT_ID", ""),
            "client_secret": os.environ.get("GOOGLE_CLIENT_SECRET", ""),
            "auth_uri": "https://accounts.google.com/o/oauth2/auth",
            "token_uri": "https://oauth2.googleapis.com/token",
            "redirect_uris": [os.environ.get("BASE_URL", "http://localhost:5000") + "/auth/callback"],
        }
    }
    f = Flow.from_client_config(cfg, scopes=_SHEETS_SCOPES, state=state)
    f.redirect_uri = cfg["web"]["redirect_uris"][0]
    return f

@app.route("/populate-sheet")
def populate_sheet_start():
    """Initiate OAuth flow to populate the onboarding instruction sheet."""
    if not os.environ.get("GOOGLE_CLIENT_ID"):
        return "GOOGLE_CLIENT_ID not configured in .env", 500
    flow = _build_sheets_flow(state="__populate_sheet__")
    auth_url, _ = flow.authorization_url(prompt="consent", access_type="offline")
    return redirect(auth_url)

def _do_populate_sheet(creds_dict):
    """Write all content to the instruction Google Sheet. Returns (ok, message)."""
    try:
        from googleapiclient.discovery import build as gbuild
        creds = Credentials(**creds_dict)
        if creds.expired and creds.refresh_token:
            creds.refresh(GoogleRequest())
        svc = gbuild("sheets", "v4", credentials=creds)

        # ── helpers ──
        def _rgb(r, g, b): return {"red": r/255, "green": g/255, "blue": b/255}
        BLUE_D  = _rgb(30, 82, 204);  BLUE_L  = _rgb(235, 240, 252)
        GREEN_D = _rgb(13, 145, 115); GREEN_L = _rgb(230, 245, 241)
        AMB_D   = _rgb(196, 72, 25);  AMB_L   = _rgb(250, 238, 232)
        GREY_L  = _rgb(238, 241, 247)

        def _row_bg(sid, r, bg):
            return {"repeatCell": {
                "range": {"sheetId": sid, "startRowIndex": r, "endRowIndex": r+1},
                "cell": {"userEnteredFormat": {"backgroundColor": bg}},
                "fields": "backgroundColor"}}

        def _cell(sid, r, c, bold=False, size=None, wrap=False, bg=None, italic=False):
            fmt = {}
            tf = {}
            if bold:   tf["bold"] = True
            if italic: tf["italic"] = True
            if size:   tf["fontSize"] = size
            if tf:     fmt["textFormat"] = tf
            if bg:     fmt["backgroundColor"] = bg
            if wrap:   fmt["wrapStrategy"] = "WRAP"
            fields = []
            if tf:     fields.append("textFormat")
            if bg:     fields.append("backgroundColor")
            if wrap:   fields.append("wrapStrategy")
            if not fields: return None
            return {"repeatCell": {
                "range": {"sheetId": sid, "startRowIndex": r, "endRowIndex": r+1,
                          "startColumnIndex": c, "endColumnIndex": c+1},
                "cell": {"userEnteredFormat": fmt},
                "fields": ",".join(fields)}}

        def _colw(sid, c, px):
            return {"updateDimensionProperties": {
                "range": {"sheetId": sid, "dimension": "COLUMNS",
                          "startIndex": c, "endIndex": c+1},
                "properties": {"pixelSize": px}, "fields": "pixelSize"}}

        def pad(rows, n):
            return [r + [""]*(n-len(r)) if len(r)<n else r[:n] for r in rows]

        def clear_write(title, rows, ncols):
            rows = pad(rows, ncols)
            svc.spreadsheets().values().clear(
                spreadsheetId=SHEET_ID_ONBOARDING, range=f"'{title}'").execute()
            svc.spreadsheets().values().update(
                spreadsheetId=SHEET_ID_ONBOARDING, range=f"'{title}'!A1",
                valueInputOption="RAW", body={"values": rows}).execute()

        def ensure_tab(title, all_tabs):
            if title in all_tabs: return all_tabs[title]
            resp = svc.spreadsheets().batchUpdate(
                spreadsheetId=SHEET_ID_ONBOARDING,
                body={"requests": [{"addSheet": {"properties": {"title": title}}}]}
            ).execute()
            sid = resp["replies"][0]["addSheet"]["properties"]["sheetId"]
            all_tabs[title] = sid
            return sid

        # ── get existing tabs ──
        meta = svc.spreadsheets().get(spreadsheetId=SHEET_ID_ONBOARDING).execute()
        tabs = {s["properties"]["title"]: s["properties"]["sheetId"]
                for s in meta["sheets"]}

        def find_tab(kw):
            for t in tabs:
                if all(k.lower() in t.lower() for k in kw): return t
            return None

        t1 = find_tab(["step"])   or list(tabs.keys())[0]
        t2 = find_tab(["dev"])    or list(tabs.keys())[min(1,len(tabs)-1)]
        t3 = find_tab(["amenit"]) or list(tabs.keys())[min(2,len(tabs)-1)]
        t4 = "Sample Onboarding XLSX"
        ensure_tab(t4, tabs)

        # ── content ──
        T1 = _sheet_tab1()
        T2 = _sheet_tab2()
        T3 = _sheet_tab3()
        T4 = _sheet_tab4()

        clear_write(t1, T1, 6)
        clear_write(t2, T2, 5)
        clear_write(t3, T3, 4)
        clear_write(t4, T4, 34)

        # ── formatting ──
        def fmt_tab(sid, rows, hdr_color, section_color, col_widths):
            reqs = [_colw(sid, i, px) for i, px in enumerate(col_widths)]
            reqs += [_row_bg(sid, 0, hdr_color), _row_bg(sid, 1, hdr_color)]
            reqs.append(_cell(sid, 0, 0, bold=True, size=14) or {})
            for r, row in enumerate(rows):
                v = str(row[0]) if row else ""
                if v.startswith("━━") or v.startswith("SECTION") or v.upper() == v and len(v) > 2 and r > 1:
                    reqs.append(_row_bg(sid, r, section_color))
                    for c in range(min(len(row),6)):
                        x = _cell(sid, r, c, bold=True)
                        if x: reqs.append(x)
                for c in range(min(len(row),6)):
                    x = _cell(sid, r, c, wrap=True)
                    if x: reqs.append(x)
            reqs = [x for x in reqs if x]
            if reqs:
                svc.spreadsheets().batchUpdate(
                    spreadsheetId=SHEET_ID_ONBOARDING,
                    body={"requests": reqs}).execute()

        fmt_tab(tabs[t1], T1, BLUE_D,  BLUE_L,  [55, 110, 200, 480, 380, 1])
        fmt_tab(tabs[t2], T2, GREEN_D, GREEN_L, [160, 460, 300, 160, 1])
        fmt_tab(tabs[t3], T3, AMB_D,   AMB_L,   [160, 220, 190, 340])
        fmt_tab(tabs[t4], T4, GREEN_D, GREEN_L, [55,200,160,160,160,160,160,80,80,80,80,80,80,80,80,80,80,80,80,80,80,80,80,80,80,80,80,80,80,80,80,80,80,80])

        return True, f"https://docs.google.com/spreadsheets/d/{SHEET_ID_ONBOARDING}/edit"
    except Exception as e:
        import traceback
        return False, traceback.format_exc()


def _sheet_tab1():
    return [
        ["myHQ London Workspace Onboarding — How to Fill the Onboarding Sheet", "", "", "", "", ""],
        ["Standalone guide · No tools required · Updated June 2026", "", "", "", "", ""],
        ["📄 A filled sample is in the 'Sample Onboarding XLSX' tab of this sheet (Techspace, 6 spaces, real data).", "", "", "", "", ""],
        ["", "", "", "", "", ""],
        ["STEP", "SECTION", "TITLE", "WHAT TO DO", "IMPORTANT RULES / WARNINGS", "COLUMN(S)"],

        ["01", "Preparation", "Get the blank XLSX template",
         "WHERE TO GET IT: Ask the myHQ platform team (ritvik.sharma@myhq.in or the supply ops lead) to share the blank onboarding XLSX template. It is the master file kept by the platform team — do not create one from scratch.\n\nAlternatively: download the blank template from the myHQ admin portal → Onboarding → Download Template.\n\nThe file has 24 tabs — one per product type. You only need to fill the tabs that apply to the operator's products.\n\nFor most London flexible offices (dedicated desks/private offices), the tabs you will fill are:\n  1. workspace — one row per space (ALWAYS required)\n  2. dedicated_workspace — product config\n  3. dedicated_amenities — amenity list\n  4. dedicated_price_plans — pricing\n\nAll other tabs (vo_*, flexi_*, meeting_room_*, managed_office_*, event_space_*, commercial_leasing_*) only fill if the operator offers those products.",
         "⚠ Do NOT delete unused tabs. Leave them with only the header row intact — the backend expects all 24 tabs to be present.",
         "All tabs"],

        ["02", "Input", "Assign workspace_identifier values",
         "The workspace_identifier is the primary key that links all 24 tabs together. It must be:\n  • Unique per space within the file\n  • Consistent across EVERY tab (the same number for the same space in workspace, dedicated_workspace, dedicated_amenities, etc.)\n\nWHAT TO USE: Simple integers work best — 1, 2, 3… up to 20.\n\nWHERE IT APPEARS: Every row in every product tab must start with the workspace_identifier of its parent space from the workspace tab.",
         "⚠ MAX 20 SPACES PER FILE. Split larger sets into multiple XLSX files (each with ≤20 spaces). Reuse the same template file — just clear the data rows and fill new ones.\n\n⚠ If workspace_identifier 3 appears in dedicated_amenities but not in dedicated_workspace, that space will fail product validation.",
         "workspace_identifier (all tabs)"],

        ["03", "workspace tab", "Fill core workspace fields",
         "Open the workspace tab. Fill one row per space.\n\nname — The specific centre name only. NOT the brand.\n  ✓ 'Worship Street'   ✗ 'Techspace Worship Street'\n  WHERE TO GET IT: The operator's own website or marketing materials. Use the shortest unambiguous name for the specific location.\n\naddress — Full street address including UK postcode.\n  WHERE TO GET IT: Operator website → Locations page, or Google Maps.\n  Example: '25 Worship St, London EC2A 2DX'\n\ncity_slug — Always 'london' (lowercase) for London spaces.\n\nspaceType — Use 'COWORKING' for all standard coworking/serviced office spaces.\n\nworkspaceBrand_slug — The brand's slug as registered on myHQ.\n  WHERE TO VERIFY: Check the myHQ admin panel → Brands, or ask the platform team.\n  Common London slugs: techspace · fora · workspace · runway-east · x-why · regus · spaces · signature · clubhouse · homework · labs · uncommon · mindspace · workpad\n  IWG sub-brands have separate slugs: regus, spaces, signature, clubhouse, homework, hq\n\nbuilding_name — The brand or building/provider name.\n  WHERE TO GET IT: Same as brand name. Must differ from 'name'.",
         "🚫 building_name CANNOT equal name (case-insensitive). Upload fails with buildingName: INVALID_VALUE if they match.\n\n⚠ products column is IGNORED. Products are set by which product tabs have data — not this column.",
         "name, address, city_slug, spaceType, workspaceBrand_slug, building_name"],

        ["04", "workspace tab", "Fill loc_coordinates — CRITICAL",
         "loc_coordinates is the precise location of the space.\n\nFORMAT: longitude;latitude (LONGITUDE FIRST, semicolon-separated)\n\nHOW TO GET COORDINATES (step by step):\n  1. Go to https://maps.google.com\n  2. Search for the full address (e.g. '25 Worship St, London EC2A 2DX')\n  3. Right-click on the exact pin/building on the map\n  4. The top item in the context menu shows two numbers, e.g. 51.5220333, -0.0828085\n     The FIRST number is latitude (~51.5 for London)\n     The SECOND number is longitude (~-0.1 for London)\n  5. In the XLSX, enter them REVERSED with a semicolon:\n     -0.0828085;51.5220333\n\nQUICK SANITY CHECK:\n  ✓ Longitude (first number) should be negative and between -0.5 and 0.2 for London\n  ✓ Latitude (second number) should be between 51.3 and 51.7 for London\n  ✗ If first number is ~51 and second is ~-0.1, you've swapped them — this breaks preprocessing",
         "🚫 THIS IS THE MOST COMMON UPLOAD FAILURE.\n\nLat;lng order makes preprocess geoIntersect look up a locality somewhere in Central Asia. The error message is 'Locality auto-detection failed: No display-eligible sublocality found for coordinates'.\n\nIf you see that error, the coordinates are almost certainly swapped.",
         "loc_coordinates"],

        ["05", "workspace tab", "Fill mapurl and about",
         "mapurl — Direct Google Maps link to the location.\n  HOW TO GET IT:\n  1. Go to https://maps.google.com and find the space\n  2. Click on it so the info panel opens\n  3. Click 'Share' → 'Copy link'\n  OR simply copy the URL from your browser address bar after finding the location.\n  The URL will look like: https://www.google.com/maps/place/PLACE+NAME/@51.522,-0.082,17z\n\nabout — 3–5 sentence description of the space.\n  WHAT TO INCLUDE:\n  • What type of space (premium flexible workspace / coworking / managed office)\n  • Nearest station(s) and line(s) (use TfL line names: Elizabeth line, Northern line, etc.)\n  • Price range ('private offices from £X/desk/month')\n  • 2–3 key amenities\n  • One closing statement\n\n  WHERE TO GET INFO FOR about:\n  • Operator website → the specific location page\n  • HubbleHQ listing: go to https://hubblehq.com/office-space/london and search the space name\n  • Google Maps listing (reviews / description)\n  • Any marketing PDF or brochure the operator shared\n\n  TEMPLATE TO FOLLOW:\n  '[Brand] [Centre Name] is a [type] workspace [brief location desc]. Conveniently located a short walk from [Station1] ([Line1]) and [Station2] ([Line2]). [Product type] available from £[price]/desk/month. The space is equipped with [2–3 amenities]. A fully-serviced environment designed to help businesses of all sizes thrive.'",
         "ℹ If you don't have the price yet, you can write 'pricing on request' or use a placeholder — but update before going live.",
         "mapurl, about"],

        ["06", "workspace tab", "Fill image_folder_url",
         "image_folder_url is the Google Drive folder containing all images for this space.\n\nWHERE TO GET IMAGES:\n  Priority order — stop when you have enough (aim for 5–10 photos):\n  1. Operator's own website — go to their Locations page, right-click images, Save As\n  2. HubbleHQ listing — go to https://hubblehq.com/office-space/london, search the space name, download photos from the listing\n  3. Google Maps — open the space in Maps, click Photos, right-click to save\n  4. Ask the operator directly for a photo pack (most are happy to provide)\n  5. Google Image Search: '[Brand] [Centre Name] London office'\n\nHOW TO CREATE THE DRIVE FOLDER AND GET THE URL:\n  1. Go to https://drive.google.com\n  2. Create a folder structure: Brand / Centre Name (e.g. Techspace / Worship Street)\n  3. Upload the photos (minimum 1200×800px, JPG or PNG preferred)\n  4. Right-click the centre folder → Share → click 'Restricted' → change to 'Anyone with the link' → Viewer\n  5. Click 'Copy link' — you'll get a URL like:\n     https://drive.google.com/drive/folders/1wm4qvx9zkz7oN_xoKdmi7b-rAeKSVIJA?usp=share_link\n\nCLEAN THE URL BEFORE PASTING:\n  Remove everything after the folder ID (strip '?usp=...' and '/u/0/' segments)\n  ✓ https://drive.google.com/drive/folders/1wm4qvx9zkz7oN_xoKdmi7b-rAeKSVIJA\n  ✗ https://drive.google.com/drive/folders/1wm4qvx9zkz7oN_xoKdmi7b-rAeKSVIJA?usp=share_link",
         "⚠ FOLDER MUST BE PUBLIC. The backend makes a live API call to check. If it returns 403 the upload fails with 'image_folder_url: INVALID_VALUE'.\n\n🚫 Do not upload floorplans. Filter out anything labelled 'floorplan', 'layout', 'floor plan' — these are rejected.\n\nℹ Use the same Drive folder URL in both the workspace tab AND the dedicated_workspace tab for the same space.",
         "image_folder_url"],

        ["07", "workspace tab", "Optional columns worth filling",
         "Most of these are optional but improve listing quality:\n\n  directions_connectivityDetails — LEAVE BLANK FOR LONDON.\n    This is the most counterintuitive rule: the field exists but London is not in the city enum, so filling it causes a validation failure. Leave it empty.\n\n  directions_nearestLandmark — nearest recognisable landmark.\n    WHERE TO GET IT: Google Maps → look at what major landmarks are labelled within 500m.\n\n  operational_since_mm_yyyy — when the space opened.\n    WHERE TO GET IT: Operator website (often in 'About' or press releases) or ask the operator.\n    FORMAT: MM/YYYY only. Example: 06/2019. Any other format fails.\n\n  total_number_floors — how many floors the space occupies.\n    WHERE TO GET IT: Operator website or ask.\n\n  list_of_floors — comma-separated floor numbers e.g. '1,2,3' or 'G,1,2'.\n    Only required if you're also providing floorplan_folder_url.\n\n  super_area / carpet_area — total / net floor area in sq ft.\n    WHERE TO GET IT: Operator's floorplan or marketing materials. Rightmove/CoStar also list these.",
         "ℹ directions_connectivityDetails MUST be left blank. This is a known limitation and will be fixed in a future release.",
         "directions_connectivityDetails, operational_since_mm_yyyy, total_number_floors, list_of_floors"],

        ["08", "dedicated_workspace tab", "Fill dedicated_workspace tab",
         "One row per space. Same workspace_identifier as workspace tab.\n\n  status — Always 'DRAFT' for London.\n    What it means: the space is created on the platform but hidden from search until a myHQ team member manually activates it in the admin dashboard.\n    WHERE TO ACTIVATE: myHQ admin portal → Workspaces → find by name → click Activate.\n    Only DEDICATED and MANAGED_OFFICE support DRAFT status. Flexi/VO/MR/ES go LIVE immediately.\n\n  about — Copy the same text from the workspace tab.\n\n  spaceType — 'BUSINESS_CENTRE' for managed/serviced offices. 'COWORKING' for open coworking.\n    WHERE TO CHECK: Look at the operator's own description — do they say 'managed office', 'serviced office', 'private office'? → BUSINESS_CENTRE.\n\n  workDays — Operating days. Typical: 'Monday to Sunday'\n    WHERE TO GET IT: Operator website → 'Opening hours' on the location page.\n\n  startTime / endTime — Format: HH:MM (24-hour). Typical: 08:30 and 23:59\n    WHERE TO GET IT: Same as workDays — operator's location page or ask.\n\n  image_folder_url — Same Drive folder URL as workspace tab.\n\n  popularity_score — Integer 3–9.\n    WHERE TO GET IT: See Developer Reference tab → Section 3 for the full algorithm.\n    If unsure: use 5 (average). Higher score = more prominent in search results.\n    Pre-computed scores for 275 London spaces are in live_workspace_data_scored.xlsx (available from the myHQ supply ops team).",
         "ℹ After upload the workspace is ALWAYS created as DRAFT regardless of this value. An admin must activate it — this is not automatic.",
         "status, spaceType, workDays, startTime, endTime, image_folder_url, popularity_score"],

        ["09", "dedicated_amenities tab", "Fill dedicated_amenities tab",
         "One row per amenity per space (workspace_identifier = parent space).\n\nCOLUMNS TO FILL:\n  workspace_identifier — same number as the space in workspace tab\n  amenity_slug — CHILD slug only (see Amenities Reference tab)\n  amenity_description — plain English name (e.g. 'Wifi', 'Meeting Rooms')\n  is_amenity_paid — 'FREE' or 'PAID'\n  selected_details — leave blank unless there's specific detail to add\n\nWHERE TO FIND AMENITY INFORMATION (priority order):\n\n  1. HUBBLEHQ (most complete source for London):\n     Go to https://hubblehq.com/office-space/london\n     Search for the space name. Each listing has an amenities section.\n     Use the Hubble→myHQ translation table in the Amenities Reference tab\n     to convert Hubble amenity names to myHQ slugs.\n\n  2. OPERATOR WEBSITE:\n     Navigate to the specific location page on the operator's website.\n     Look for 'Facilities', 'Amenities', or 'Building Features' sections.\n     Main operator websites:\n       Fora: https://www.foraspace.com/locations\n       Techspace: https://techspace.co.uk/locations\n       Workspace: https://www.workspace.co.uk/office-space\n       Regus/IWG: https://www.regus.com/en-gb/united-kingdom/london\n       Runway East: https://runwayea.st/locations\n       x+why: https://xandwhy.co.uk/locations\n\n  3. GOOGLE MAPS:\n     Open the space in Maps → scroll to 'About' → 'Amenities' section.\n\n  4. SAFE DEFAULTS (if no source available):\n     These are almost certainly present in any London coworking space:\n     wifi · lan · charging · separate-washroom · chairs-desks · security-personnel · meeting-rooms · conference-room",
         "🚫 ONLY CHILD SLUGS. Parent slugs (beverages-parent, etc.) are rejected.\n🚫 DO NOT ADD: reception · concierge · mail-handling (not supported for DEDICATED product).\n\n⚠ The Amenities Reference tab in this sheet has the full approved slug list and the complete Hubble→myHQ translation table.",
         "amenity_slug, amenity_description, is_amenity_paid"],

        ["10", "dedicated_price_plans tab", "Fill dedicated_price_plans tab",
         "One row per pricing tier per space.\n\nCOLUMNS:\n  workspace_identifier — same as parent space\n  unit — always 'SEAT'\n  paymentCycle — always 'MONTHLY'\n  seatType — 'DEDICATED_DESKS' for private offices/desks\n  amount — price per DESK per MONTH in GBP (e.g. 700)\n  capacity — number of desks at this price tier (typically 1)\n  rackPrice — rack/list price. Use same as amount if no discount\n  [col 10] — same as capacity\n  inventoryCount — total desks available in this space\n  inventoryAvailable — desks currently available for booking\n\nWHERE TO GET PRICING:\n  1. Operator's inventory sheet / rate card (ask the operator or account manager)\n  2. HubbleHQ listing — usually shows price range in the hero section\n  3. Operator website — most show 'from £X/month' on location pages\n  4. CoStar / Rightmove Commercial (for market rate reference)\n\n  Note: price should be per DESK per MONTH in GBP.\n  If you have a total office price and need per-desk: divide total by number of desks.\n  If you only have a per-OFFICE price and don't know the desk count: enter the total price with capacity=1.\n\nEXAMPLE ROW (Techspace Worship Street — 10 desks at £700/desk):\n  1 |  | SEAT | MONTHLY | DEDICATED_DESKS |  | 700 | 1 | 700 | 1 | 10 | 10 |",
         "ℹ If an operator offers multiple office configurations at different price points, add one row per price tier (e.g. small office at £600/desk, large office at £500/desk).\n\nℹ inventoryCount and inventoryAvailable can be the same if all desks are available now.",
         "unit, paymentCycle, seatType, amount, capacity, rackPrice, inventoryCount"],

        ["11", "Amenities", "Getting amenities when the operator's source has none",
         "Use this decision tree:\n\n1. TRY HUBBLEHQ FIRST (fastest, most complete):\n   URL: https://hubblehq.com/office-space/london\n   → Search for the space name\n   → Click into the listing\n   → Scroll to the amenities/features section\n   → Cross-reference with the translation table in the Amenities Reference tab of this sheet\n\n2. TRY THE OPERATOR WEBSITE:\n   → Google '[Operator name] [Centre name] London'\n   → Navigate to the specific location page\n   → Look for 'Facilities', 'Features', 'What's included'\n\n3. TRY GOOGLE MAPS:\n   → Search the address in Google Maps\n   → Click the location pin → scroll to 'About'\n   → Google often shows key amenities (wifi, parking, etc.)\n\n4. SAFE FALLBACK DEFAULTS:\n   Always safe to add for any London coworking space:\n   wifi · lan · charging · separate-washroom · chairs-desks\n   security-personnel · meeting-rooms · conference-room\n\n5. HUBBLE TRANSLATION (quick reference):\n   coffee-n-tea → coffee + tea + tea-coffee-snacks\n   phone-booths → phone-booth\n   disabled-access → ramp + lift\n   secure-access → security-personnel + 24-7-access\n   bike-storage → bike-storage\n   showers → showers\n   printing → printer + printer-scanner\n   parking → four-wheeler-parking + two-wheeler-parking\n   Full table in Amenities Reference tab →",
         "⚠ Only add amenities you can verify. Listing a non-existent amenity leads to customer complaints.\n\n🚫 Drop these Hubble slugs — they have no myHQ equivalent or are unsupported for DEDICATED:\n   reception · concierge · mailing-address · cleaning · events-n-talks · utilities",
         "amenity_slug (dedicated_amenities tab)"],

        ["12", "Submission", "Pre-submit checklist and who to send to",
         "RUN THIS CHECKLIST before submitting:\n\n  ✓ workspace_identifier — unique integers, same value used in all tabs\n  ✓ name ≠ building_name — must be different (e.g. 'Worship Street' vs 'Techspace')\n  ✓ loc_coordinates — LONGITUDE FIRST (e.g. -0.0828085;51.5220333)\n     Verify: longitude should be negative (~-0.1), latitude should be ~51.5\n  ✓ workspaceBrand_slug — exists on myHQ (verify in admin portal → Brands)\n  ✓ city_slug — 'london' (lowercase, no spaces)\n  ✓ image_folder_url — public Drive folder, canonical format, no ?usp= suffix\n  ✓ directions_connectivityDetails — BLANK for London\n  ✓ amenity_slug — child slugs only, no reception/concierge/mail-handling\n  ✓ amount in dedicated_price_plans — GBP per desk per month (not pence)\n  ✓ max 20 spaces in the file (split into multiple files if more)\n  ✓ all 24 tabs present in the file (even if empty except for headers)\n\nWHO TO SEND THE XLSX TO:\n  Email: ritvik.sharma@myhq.in (supply ops) or platform team\n  Subject: '[Operator Name] London Onboarding XLSX — [N] spaces'\n  Include: the XLSX file, operator name, number of spaces, any notes on edge cases\n\nWHAT HAPPENS NEXT:\n  1. Platform team uploads the XLSX via the myHQ admin portal\n  2. Preprocess job runs (parallel, ~1 min for 20 spaces)\n  3. If all preprocess entries succeed: process job runs (sequential)\n  4. Completion email sent to the submitter with per-space results\n  5. Each workspace created as DRAFT — platform team activates manually\n  6. Activated workspaces appear in search results within ~5 minutes",
         "🚫 ONE FAILED PREPROCESS ENTRY BLOCKS THE ENTIRE BATCH. Fix errors and re-submit the full file.\n\nℹ If the completion email shows DUPLICATE_DATA for some spaces, those spaces already exist on the platform — check if they need updating rather than re-onboarding.\n\nℹ If you get WORKSPACE_VALIDATION_FAILED with no specific errors (workspace: null), it's usually a COMMERCIAL_LEASING + other products conflict.",
         "All columns"],
    ]

def _sheet_tab2():
    return [
        ["myHQ Workspace Onboarding — Developer Reference", "", "", "", ""],
        ["Backend API, validation rules, popularity score, Hubble fallback · June 2026", "", "", "", ""],
        ["", "", "", "", ""],

        ["SECTION 1", "BACKEND API FLOW (Preprocess → Process)", "", "", ""],
        ["Overview", "Two-phase async pipeline. Caller uploads XLSX to S3, triggers Preprocess, polls until done, then triggers Process.", "", "", ""],
        ["", "", "", "", ""],
        ["PHASE", "ENDPOINT", "KEY BEHAVIOUR", "FAILURE MODE", "BLOCKER?"],
        ["Preprocess", "POST /workspace/admin/onboarding/create/preprocess",
         "Runs PARALLEL per entry. Parses all sheets, validates count ≤20, resolves mainLocality_slug from loc_coordinates (lng;lat geoIntersect).\n\nFor each entry: checks workspace data present → builds product JSON → checks required sub-docs → resolves locality.\n\nJob marked PROCESSED even if some entries have state:FAILURE.",
         "Entry state: FAILURE (per-entry, does not block job status)",
         "Whole batch blocked if ANY entry fails — Process rejects if any state=FAILURE"],
        ["Process", "POST /workspace/admin/onboarding/create/process",
         "Runs SEQUENTIALLY per entry (not parallel).\n\nPer entry stages:\n1. WORKSPACE_VALIDATION — field + DB validation\n2. DUPLICATE_CHECK — name+address+brand ObjectId\n3. PRODUCT_VALIDATION — per product (order: Dedicated→MO→CL→Flexi→VO→MR→ES)\n   NOTE: Meeting Room and Event Space must run AFTER Flexi\n4. WORKSPACE_CREATION — base doc (always DRAFT)\n5. PRODUCT_CREATION — per product doc\n6. POST_CREATION — currently no-op\n\nCompletion email sent regardless.",
         "Per-entry errorStage field set (see error table below)",
         "No — one entry failure does not block other entries"],
        ["Cleanup", "Automatic on failure",
         "If Stages 4 or 5 fail after workspace creation, automatic rollback deletes: dedicated, MO, flexi, VO, meeting room, event space data, and base workspace document.",
         "", ""],
        ["", "", "", "", ""],
        ["ERROR STAGE", "MEANING", "workspace field in response", "", ""],
        ["WORKSPACE_VALIDATION_FAILED", "Field/DB validation failed at workspace level", "Array of field errors OR null (unusual)", "", ""],
        ["DUPLICATE_DATA", "Same name + address + brand ObjectId already in DB", "Not set", "", ""],
        ["PRODUCT_VALIDATION_FAILED", "One or more product validations failed", "Not set", "", ""],
        ["WORKSPACE_CREATION_FAILED", "DB insert of base workspace document failed", "Not set", "", ""],
        ["PRODUCT_CREATION_FAILED", "DB insert of a product space document failed", "Not set", "", ""],
        ["POST_CREATION_UPDATE", "Post-creation hook failed (currently no-op)", "Not set", "", ""],
        ["", "", "", "", ""],

        ["SECTION 2", "COLUMN VALIDATION RULES (workspace tab)", "", "", ""],
        ["COLUMN", "FORMAT / ENUM", "VALIDATION", "LEAVE BLANK FOR LONDON?", ""],
        ["workspace_identifier", "String or integer", "Primary key; must be unique and consistent across all tabs", "No", ""],
        ["name", "String", "Required; must differ from building_name (case-insensitive)", "No", ""],
        ["city_slug", "Enum string", "Required; must exist in cities collection. Use: london", "No", ""],
        ["loc_coordinates", "lng;lat — LONGITUDE FIRST", "Required; both values must be finite floats; geoIntersects locality polygon", "No", ""],
        ["spaceType", "Enum: COWORKING, OFFICE, etc.", "Required; must be valid spaceTypeEnum", "No", ""],
        ["workspaceBrand_slug", "String slug", "Required unless product=COMMERCIAL_LEASING; must exist in workspacebrands collection", "No", ""],
        ["building_name", "String", "Optional; cannot equal name (except for COMMERCIAL_LEASING)", "No", ""],
        ["image_folder_url", "https://drive.google.com/drive/folders/ID", "Optional; Drive API call verifies public accessibility", "No", ""],
        ["directions_connectivityDetails", "Structured string", "Validated against city enum — London NOT in enum yet", "YES — must be blank", ""],
        ["operational_since_mm_yyyy", "MM/YYYY", "Strict format validation", "Yes", ""],
        ["list_of_floors", "Comma-separated integers", "Required if floorplan_folder_url set; count must not exceed total_number_floors", "Yes", ""],
        ["floor_configs", "floor:area:seats,...", "Each floor key must appear in list_of_floors; floorSuperArea and seatingNum must be >0", "Yes", ""],
        ["", "", "", "", ""],

        ["SECTION 3", "POPULARITY SCORE ALGORITHM (4 stages)", "", "", ""],
        ["", "Full methodology document: myHQ_Popularity_Index_Methodology_Dev.md", "", "", ""],
        ["STAGE", "NAME", "FORMULA / LOGIC", "OUTPUT", ""],
        ["1", "Quality Score",
         "70% Bayesian Google Rating:\n  M = 4.50 (global mean), C = 25 (prior weight)\n  bayesian = (C×M + n×r) / (C+n)  [n=review count, r=avg rating]\n  s_google = (bayesian − 1) / 4 × 10\n\n30% Brand Consistency:\n  fraction of brand's spaces with bayesian_avg > 4.50★, × 10\n  IWG sub-brands pooled: Regus, Spaces, Signature, Clubhouse, HomeWork, HQ\n\nquality_score = 0.70 × s_google + 0.30 × s_brand",
         "0–10", ""],
        ["2", "MMR Re-ranking",
         "Greedy diversity pass. Positions 1–3 pinned to best in each price tier\n(Budget ≤ £430, Mid £431–629, Premium > £629).\n\nadjusted = quality − 0.60 × brand_count_above − 0.45 × tier_count_above",
         "Rank 1–275", ""],
        ["3", "Raw Integer", "275 ranks → 10 buckets: raw = max(1, 10 − floor(rank × 10/275))", "1–10", ""],
        ["4", "Scale to 3–9", "popularity_score = round(3 + (raw − 1) × 6 / 9)", "3–9", ""],
        ["", "", "", "", ""],
        ["BRAND CONSISTENCY (June 2026)", "", "", "", ""],
        ["Brand", "Spaces", "% above 4.50★", "s_brand", ""],
        ["Uncommon / Runway East / Mindspace", "5 / 8 / 3", "100%", "10.0", ""],
        ["Techspace", "6", "83%", "8.3", ""],
        ["x+why", "8", "75%", "7.5", ""],
        ["IWG (all sub-brands)", "81", "43%", "4.3", ""],
        ["Workpad", "45", "33%", "3.3", ""],
        ["Fora", "60", "32%", "3.2", ""],
        ["Workspace Group", "50", "12%", "1.2", ""],
        ["LABS", "9", "0%", "0.0", ""],
        ["", "", "", "", ""],

        ["SECTION 4", "HUBBLE AMENITY FALLBACK (automated in onboarding tool)", "", "", ""],
        ["Purpose", "When a space's amenities list is only the baseline 4 (wifi/LAN/charging/power-backup) or empty, look up Hubble London inventory CSV for a better amenity set.", "", "", ""],
        ["", "", "", "", ""],
        ["STEP", "LOGIC", "", "", ""],
        ["1 — Index", "Read hubble_london_inventory.csv. Each row name follows 'Brand - Area - Centre' format. Index by (brand_slug, centre_name_lower) → list of Hubble slugs.", "", "", ""],
        ["2 — Match", "Exact case-insensitive match on (brand_slug, centre_name_lower). IWG sub-brands also try 'regus' as fallback brand key.", "", "", ""],
        ["3 — Translate", "Map Hubble slugs to myHQ child slugs via translation table (see Amenities Reference tab). Drop parent slugs and DEDICATED-unsupported slugs (reception, concierge, mail-handling).", "", "", ""],
        ["4 — Merge", "Union with existing amenity set, re-sorted into canonical APPROVED_AMENITIES order.", "", "", ""],
        ["Manual process", "If doing this manually (without the tool): go to hubblehq.com, find the space, copy its amenities, apply the translation table in the Amenities Reference tab.", "", "", ""],
        ["", "", "", "", ""],

        ["SECTION 5", "KEY GOTCHAS — most common failure causes", "", "", ""],
        ["GOTCHA", "RULE", "PHASE", "SYMPTOM", ""],
        ["Coordinates reversed", "loc_coordinates must be lng;lat (LONGITUDE FIRST). London: lng ≈ -0.1, lat ≈ 51.5", "Pre + Process", "'Locality auto-detection failed' or 'Coordinates outside country bounds'", ""],
        ["Batch gate", "ALL preprocess entries must be state:SUCCESS. One failure blocks entire batch from processing.", "Process", "'Workspace preprocessing job had failed entries'", ""],
        ["buildingName = name", "buildingName cannot equal name (except COMMERCIAL_LEASING).", "Process", "WORKSPACE_VALIDATION_FAILED: buildingName: INVALID_VALUE", ""],
        ["products column ignored", "Products determined by which product sheets have data rows — not the products column.", "Preprocess", "Missing product or unexpected product in result", ""],
        ["COMMERCIAL_LEASING isolation", "CL workspace cannot have any other product sheets populated.", "Process", "WORKSPACE_VALIDATION_FAILED: workspace: null", ""],
        ["Workspace always DRAFT", "Base workspace always DRAFT. Only DEDICATED and MO support DRAFT from sheet. Flexi/VO/MR/ES go LIVE immediately.", "Process", "Space live before manual activation", ""],
        ["Drive URL format", "Only https://drive.google.com/drive/folders/FOLDER_ID accepted. Must be publicly accessible.", "Process", "WORKSPACE_VALIDATION_FAILED: image_folder_url: INVALID_VALUE", ""],
        ["connectivityDetails London", "London not in city enum for this field. Filling it causes validation failure.", "Process", "WORKSPACE_VALIDATION_FAILED: connectivityDetails error", ""],
        ["Locality resolved twice", "Locality resolved independently in Preprocess and Process. Border coordinates may fail one but not the other.", "Both", "Silent WORKSPACE_VALIDATION_FAILED", ""],
        ["brand_slug validated twice", "Brand slug checked in validateWorkspaceDataSlugsFromDb AND getWorkspaceBrand. Must exist in DB.", "Process", "WORKSPACE_VALIDATION_FAILED: workspaceBrand: UNKNOWN_SLUG", ""],
        ["Meeting Room / Event Space order", "MR and ES must be validated AFTER Flexi (they depend on validated Flexi data).", "Process", "PRODUCT_VALIDATION_FAILED for MR or ES", ""],
        ["", "", "", "", ""],

        ["SECTION 6", "REQUIRED SUB-DOCUMENTS PER PRODUCT", "", "", ""],
        ["PRODUCT", "REQUIRED TABS", "", "", ""],
        ["DEDICATED", "dedicated_workspace + dedicated_price_plans + dedicated_amenities", "", "", ""],
        ["FLEXI", "flexi_workspace + flexi_price_plans + flexi_amenities", "", "", ""],
        ["VIRTUAL_OFFICE", "vo_workspace + vo_price_plans", "", "", ""],
        ["MEETING_ROOM", "meeting_room_workspace + meeting_room_inventories", "", "", ""],
        ["MANAGED_OFFICE", "managed_office_workspace + managed_office_price_plans + managed_office_amenities", "", "", ""],
        ["COMMERCIAL_LEASING", "commercial_leasing_workspace + commercial_leasing_price_plans + commercial_leasing_amenities (CANNOT coexist with other products)", "", "", ""],
        ["EVENT_SPACE", "event_space_workspace + event_space_inventories + event_space_amenities", "", "", ""],
    ]

def _sheet_tab3():
    return [
        ["myHQ Workspace Onboarding — Amenities Reference", "", "", ""],
        ["Standard amenities, Hubble translation table, full approved slug list · June 2026", "", "", ""],
        ["", "", "", ""],

        ["SECTION 1", "STANDARD AMENITIES — verify these for every space", "", ""],
        ["These show as filter options on the myHQ platform. Always check all that apply.", "", "", ""],
        ["", "", "", ""],
        ["STATUS", "Display Name", "Slug (use in amenity_slug column)", "Notes"],
        ["✅ Almost always in London", "Wifi",                    "wifi",                       "High-speed internet"],
        ["✅ Almost always in London", "LAN",                     "lan",                        "Hardwired ethernet"],
        ["✅ Almost always in London", "Charging",                "charging",                   "Power at desks"],
        ["✅ Almost always in London", "Separate Washroom",       "separate-washroom",          "Dedicated floor WC"],
        ["✅ Almost always in London", "Chairs & Desks",          "chairs-desks",               "Furnished"],
        ["✅ Almost always in London", "Security Personnel",      "security-personnel",         "Reception / security"],
        ["✅ Almost always in London", "Meeting Rooms",           "meeting-rooms",              "Bookable rooms"],
        ["✅ Almost always in London", "Conference Room",         "conference-room",            "Boardroom / larger room"],
        ["🔵 Add if present",          "Printer",                 "printer",                    ""],
        ["🔵 Add if present",          "Printer/Scanner",         "printer-scanner",            ""],
        ["🔵 Add if present",          "Tea",                     "tea",                        ""],
        ["🔵 Add if present",          "Coffee",                  "coffee",                     ""],
        ["🔵 Add if present",          "Tea/Coffee & Snacks",     "tea-coffee-snacks",          "Add all 3 if hot drinks available"],
        ["🔵 Add if present",          "Pantry Area",             "pantry-area",                "Kitchen / pantry"],
        ["🔵 Add if present",          "Differently-abled Friendly", "ramp",                   "Wheelchair accessible"],
        ["🔵 Add if present",          "Lift",                    "lift",                       "Elevator access"],
        ["🔵 Add if present",          "Breakout & Recreational Area", "breakout-recreational-area", "Lounge / chill area"],
        ["🔵 Add if present",          "Power Backup",            "power-backup",               "UPS / generator"],
        ["🔵 Add if present",          "Air Conditioners",        "air-conditioner",            "Climate control"],
        ["🔵 Add if present",          "Phone Booth",             "phone-booth",                "Private call pod"],
        ["🔵 Add if present",          "Showers",                 "showers",                    ""],
        ["🔵 Add if present",          "Bike Storage",            "bike-storage",               ""],
        ["🔵 Add if present",          "Lockers",                 "lockers",                    ""],
        ["🔵 Add if present",          "24/7 Access",             "24-7-access",                ""],
        ["🔵 Add if present",          "Outdoor Space",           "outdoor-space",              ""],
        ["🚫 DO NOT ADD",              "Reception",               "reception",                  "Not supported for DEDICATED — causes upload error"],
        ["🚫 DO NOT ADD",              "Concierge",               "concierge",                  "Not supported for DEDICATED — causes upload error"],
        ["🚫 DO NOT ADD",              "Mail Handling",           "mail-handling",              "Not supported for DEDICATED — causes upload error"],
        ["", "", "", ""],

        ["SECTION 2", "HUBBLE → myHQ TRANSLATION TABLE", "", ""],
        ["When sourcing amenities from HubbleHQ, use this table to translate Hubble's amenity names to myHQ child slugs.", "", "", ""],
        ["", "", "", ""],
        ["Hubble amenity name / slug", "myHQ child slug(s) to add", "Notes", ""],
        ["coffee-n-tea / Coffee & Tea", "coffee · tea · tea-coffee-snacks", "Add all three", ""],
        ["phone-booths / Phone Booths", "phone-booth", "", ""],
        ["bike-storage / Bike Storage", "bike-storage", "", ""],
        ["showers / Showers", "showers", "", ""],
        ["pets-allowed / Pets Allowed", "pet-friendly", "", ""],
        ["disabled-access / Disabled Access", "ramp · lift", "Add both", ""],
        ["kitchen / Kitchen", "kitchen", "", ""],
        ["printing / Printing", "printer · printer-scanner", "Add both", ""],
        ["event-space / Event Space", "event-space", "", ""],
        ["secure-access / Secure Access", "security-personnel · 24-7-access", "Add both", ""],
        ["wifi / Wifi", "wifi · lan", "Add LAN too", ""],
        ["roof-terrace / Roof Terrace", "outdoor-space · outdoor-seating", "Add both", ""],
        ["24hr-access / 24hr Access", "24-7-access", "", ""],
        ["lockers / Lockers", "lockers", "", ""],
        ["furniture / Furniture", "chairs-desks", "", ""],
        ["fruit-n-snacks / Fruit & Snacks", "snacks-drinks · tea-coffee-snacks", "", ""],
        ["breakout-space / Breakout Space", "breakout-recreational-area · lounge-area", "", ""],
        ["meeting-rooms / Meeting Rooms", "meeting-rooms · conference-room", "Add both", ""],
        ["gym / Gym", "gym · fitness-centre", "Add both", ""],
        ["cafe / Café", "onsite-cafe · coffee · tea", "Add all three", ""],
        ["parking / Parking", "four-wheeler-parking · two-wheeler-parking", "Add both", ""],
        ["reception / Reception", "— DROPPED", "Not supported for DEDICATED product", ""],
        ["concierge / Concierge", "— DROPPED", "Not supported for DEDICATED product", ""],
        ["mailing-address / Mailing Address", "— DROPPED", "Virtual office feature only", ""],
        ["cleaning / Cleaning", "— DROPPED", "No myHQ equivalent", ""],
        ["events-n-talks / Events & Talks", "— DROPPED", "No myHQ equivalent", ""],
        ["utilities / Utilities", "— DROPPED", "No myHQ equivalent", ""],
        ["", "", "", ""],

        ["SECTION 3", "FULL APPROVED SLUG LIST (DEDICATED product) — CHILD SLUGS ONLY", "", ""],
        ["Never use parent slugs. The backend rejects them.", "", "", ""],
        ["", "", "", ""],
        ["Category", "Display Name", "Slug", ""],
        ["Connectivity",      "Wifi",                          "wifi",                       ""],
        ["Connectivity",      "LAN",                           "lan",                        ""],
        ["Connectivity",      "Charging",                      "charging",                   ""],
        ["Connectivity",      "Power Backup",                  "power-backup",               ""],
        ["Meetings",          "Meeting Rooms",                 "meeting-rooms",              ""],
        ["Meetings",          "Conference Room",               "conference-room",            ""],
        ["Meetings",          "Brainstorming Room",            "brainstorming-room",         ""],
        ["Meetings",          "Training Room",                 "training-room",              ""],
        ["Meetings",          "Event Space",                   "event-space",                ""],
        ["Meetings",          "Phone Booth",                   "phone-booth",                ""],
        ["Break & Social",    "Breakout & Recreational Area",  "breakout-recreational-area", ""],
        ["Break & Social",    "Lounge Area",                   "lounge-area",                ""],
        ["Break & Social",    "Outdoor Seating",               "outdoor-seating",            ""],
        ["Break & Social",    "Outdoor Space",                 "outdoor-space",              ""],
        ["Break & Social",    "Nursing Room",                  "nursing-room",               ""],
        ["Break & Social",    "Library",                       "library",                    ""],
        ["Food & Drink",      "Cafeteria",                     "cafeteria",                  ""],
        ["Food & Drink",      "Kitchen",                       "kitchen",                    ""],
        ["Food & Drink",      "Onsite Café",                   "onsite-cafe",                ""],
        ["Food & Drink",      "Pantry Area",                   "pantry-area",                ""],
        ["Food & Drink",      "Tea/Coffee & Snacks",           "tea-coffee-snacks",          ""],
        ["Food & Drink",      "Coffee",                        "coffee",                     ""],
        ["Food & Drink",      "Tea",                           "tea",                        ""],
        ["Food & Drink",      "Water",                         "water",                      ""],
        ["Food & Drink",      "Beer & Wine",                   "beer-wine",                  ""],
        ["Food & Drink",      "Snacks & Drinks",               "snacks-drinks",              ""],
        ["Food & Drink",      "Nearby Eateries",               "nearby-eateries",            ""],
        ["Washrooms",         "Separate Washroom",             "separate-washroom",          ""],
        ["Washrooms",         "Single/Unisex Washroom",        "unisex-washroom",            ""],
        ["Washrooms",         "Washroom Near Premise",         "washroom-in-complex",        ""],
        ["Fitness",           "Gym",                           "gym",                        ""],
        ["Fitness",           "Fitness Centre",                "fitness-centre",             ""],
        ["Fitness",           "Wellness Centre",               "wellness-centre",            ""],
        ["Fitness",           "Wellness Room",                 "wellness-room",              ""],
        ["Fitness",           "Showers",                       "showers",                    ""],
        ["Fitness",           "Bike Storage",                  "bike-storage",               ""],
        ["Safety",            "Security Personnel",            "security-personnel",         ""],
        ["Safety",            "Smoke Alarms",                  "smoke-alarm",                ""],
        ["Safety",            "Fire Extinguisher",             "fire-extinguisher",          ""],
        ["Safety",            "First Aid Kit",                 "first-aid-kit",              ""],
        ["Accessibility",     "Lift",                          "lift",                       ""],
        ["Accessibility",     "Differently-abled Friendly",   "ramp",                       ""],
        ["Accessibility",     "24/7 Access",                   "24-7-access",                ""],
        ["Environment",       "Air Conditioners",              "air-conditioner",            ""],
        ["Environment",       "Air Filters",                   "air-filters",                ""],
        ["Environment",       "Indoor Plants",                 "indoor-plants",              ""],
        ["Environment",       "Pet Friendly",                  "pet-friendly",               ""],
        ["Parking",           "2 Wheeler Parking",             "two-wheeler-parking",        ""],
        ["Parking",           "4 Wheeler Parking",             "four-wheeler-parking",       ""],
        ["Transport",         "Metro Connectivity",            "metro",                      ""],
        ["Transport",         "Shuttle",                       "shuttle",                    ""],
        ["Transport",         "Bus",                           "bus",                        ""],
        ["Transport",         "Rental Cycles / EVs",           "rental-bikes",               ""],
        ["Equipment",         "Lockers",                       "lockers",                    ""],
        ["Equipment",         "Storage Space",                 "storage-space",              ""],
        ["Equipment",         "Printer",                       "printer",                    ""],
        ["Equipment",         "Printer/Scanner",               "printer-scanner",            ""],
        ["Equipment",         "Stationery",                    "stationery",                 ""],
        ["Equipment",         "Chairs & Desks",                "chairs-desks",               ""],
    ]

def _sheet_tab4():
    return [
        ["SAMPLE ONBOARDING SHEET — Techspace (6 spaces, real data from June 2026 upload)", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["Use this as reference when filling your own XLSX. See column headers carefully — loc_coordinates is lng;lat (longitude first).", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["━━ workspace tab ━━", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["workspace_identifier","name","contact_emails","contact_phones","address","city_slug","loc_coordinates","mapurl","about","spaceType","products (IGNORED)","workspaceBrand_slug","directions_connectivityDetails","directions_nearestLandmark","directions_nearestBus","spaceDetails_light","spaceDetails_sound","spaceDetails_seat","building_name","tech_park_name","operational_since_mm_yyyy","image_folder_url","ext_image_folder_url","total_number_floors","list_of_floors","floor_configs","floorplan_folder_url","building_type","super_area","carpet_area","total_seatings","directions_nearestAirport","",""],
        [1,"Techspace","","","25 Worship St, London EC2A 2DX","london","-0.0828085;51.5220333","https://www.google.com/maps/place/Techspace+Worship+Street/@51.5220333,-0.0828085,17z","Techspace Worship Street is a premium flexible workspace in London's financial district. Conveniently located a short walk from London Liverpool Street (Elizabeth line) and London Liverpool Street (National Rail). Private offices available from £700/desk/month. The space is equipped with high-speed internet, charging stations, shower facilities, reception services. A fully-serviced environment designed to help businesses of all sizes thrive.","COWORKING","DEDICATED_OFFICE","techspace","","","","","","","Techspace Worship Street","","","https://drive.google.com/drive/folders/1wm4qvx9zkz7oN_xoKdmi7b-rAeKSVIJA?usp=share_link","","","","","","","","","",""],
        [2,"Techspace","","","32-38 Scrutton Street, London EC2A 4RQ","london","-0.0823319;51.5232383","https://www.google.com/maps/place/Techspace+Scrutton+Street/@51.5232383,-0.0823319,17z","Techspace Scrutton Street is a premium flexible workspace. Conveniently located a short walk from Shoreditch High Street (London Overground) and Old Street (Northern line). Private offices available from £680/desk/month.","COWORKING","DEDICATED_OFFICE","techspace","","","","","","","Techspace Scrutton Street","","","https://drive.google.com/drive/folders/15opjKCS3TKDuG4N_s-ace0hcYnSk4flk?usp=share_link","","","","","","","","","",""],
        [3,"Techspace","","","9-13 St Andrew Street, London, EC4A 3AF","london","-0.1067355;51.5168513","","Techspace St Andrew Street — Flexible Office Space in Chancery Lane. Conveniently located a short walk from City Thameslink (National Rail) and Chancery Lane (Central line). Private offices available from £650/desk/month.","COWORKING","DEDICATED_OFFICE","techspace","","","","","","","Techspace St Andrew Street","","","https://drive.google.com/drive/folders/1DHIhJTJNQGDRNjGe9XAXWy-JI2oto3_U?usp=share_link","","","","","","","","","",""],
        [4,"Techspace","","","25 Luke St, London EC2A 4DS","london","-0.082575;51.523981","","Techspace Shoreditch — 25 Luke St. Conveniently located a short walk from Shoreditch High Street and Old Street. Private offices from £570/desk/month.","COWORKING","DEDICATED_OFFICE","techspace","","","","","","","Techspace Shoreditch","","","https://drive.google.com/drive/folders/1y-jdyygq-hL-VahUbm3Y0oQA2OppQSbp?usp=share_link","","","","","","","","","",""],
        [5,"Techspace","","","241 Southwark Bridge Rd, London SE1 6FP","london","-0.0959117;51.5001317","","Techspace Southwark — premium flexible workspace. Conveniently located a short walk from Borough (Northern line) and London Bridge (Jubilee/Northern lines). Private offices from £700/desk/month.","COWORKING","DEDICATED_OFFICE","techspace","","","","","","","Techspace Southwark","","","","","","","","","","","",""],
        [6,"Techspace","","","12 Hammersmith Grove, London W6 7AP","london","-0.2215;51.4934","","Techspace Hammersmith Grove — flexible workspace in West London. Conveniently located a short walk from Hammersmith (District/Piccadilly/Circle lines). Private offices from £600/desk/month.","COWORKING","DEDICATED_OFFICE","techspace","","","","","","","Techspace Hammersmith Grove","","","","","","","","","","","",""],
        ["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["━━ dedicated_workspace tab ━━", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["workspace_identifier","status","about","promotionalOffers_title","promotionalOffers_description","promotionalOffers_type","featureTags","spaceType","workDays","startTime","endTime","image_folder_url","popularity_score",""],
        [1,"DRAFT","(same about text as workspace tab)","","","","","BUSINESS_CENTRE","Monday to Sunday","08:30","23:59","https://drive.google.com/drive/folders/1wm4qvx9zkz7oN_xoKdmi7b-rAeKSVIJA?usp=share_link",5,""],
        [2,"DRAFT","(same about text)","","","","","BUSINESS_CENTRE","Monday to Sunday","08:30","23:59","https://drive.google.com/drive/folders/15opjKCS3TKDuG4N_s-ace0hcYnSk4flk?usp=share_link",5,""],
        [3,"DRAFT","(same about text)","","","","","BUSINESS_CENTRE","Monday to Sunday","08:30","23:59","https://drive.google.com/drive/folders/1DHIhJTJNQGDRNjGe9XAXWy-JI2oto3_U?usp=share_link",5,""],
        [4,"DRAFT","(same about text)","","","","","BUSINESS_CENTRE","Monday to Sunday","08:30","23:59","https://drive.google.com/drive/folders/1y-jdyygq-hL-VahUbm3Y0oQA2OppQSbp?usp=share_link",5,""],
        [5,"DRAFT","(same about text)","","","","","BUSINESS_CENTRE","Monday to Sunday","08:30","23:59","",6,""],
        [6,"DRAFT","(same about text)","","","","","BUSINESS_CENTRE","Monday to Sunday","08:30","23:59","",6,""],
        ["", "", "", "", "", "", "", "", "", "", "", "", "", ""],
        ["━━ dedicated_amenities tab (workspace_identifier=1 shown; repeat same slugs for all spaces) ━━","","","",""],
        ["workspace_identifier","amenity_slug","amenity_description","is_amenity_paid","selected_details"],
        [1,"lan","LAN","FREE",""],
        [1,"wifi","Wifi","FREE",""],
        [1,"charging","Charging","FREE",""],
        [1,"meeting-rooms","Meeting Rooms","FREE",""],
        [1,"conference-room","Conference Room","FREE",""],
        [1,"separate-washroom","Separate Washroom","FREE",""],
        [1,"security-personnel","Security Personnel","FREE",""],
        [1,"chairs-desks","Chairs & Desks","FREE",""],
        [1,"tea","Tea","FREE",""],
        [1,"coffee","Coffee","FREE",""],
        [1,"tea-coffee-snacks","Tea/Coffee & Snacks","FREE",""],
        [1,"printer","Printer","FREE",""],
        [1,"printer-scanner","Printer/Scanner","FREE",""],
        [1,"showers","Showers","FREE",""],
        [1,"bike-storage","Bike Storage","FREE",""],
        [1,"lockers","Lockers","FREE",""],
        [1,"breakout-recreational-area","Breakout & Recreational Area","FREE",""],
        [1,"air-conditioner","Air Conditioners","FREE",""],
        [1,"lift","Lift","FREE",""],
        [1,"ramp","Differently-abled Friendly","FREE",""],
        [1,"power-backup","Power Backup","FREE",""],
        ["... repeat with workspace_identifier 2, 3, 4, 5, 6 using same slug pattern", "","","",""],
        ["","","","",""],
        ["━━ dedicated_price_plans tab ━━","","","","","","","","","","","","",""],
        ["workspace_identifier","description","unit","paymentCycle","seatType","planAmenities","amount","capacity","rackPrice","","inventoryCount","inventoryAvailable","imageUrl",""],
        [1,"","SEAT","MONTHLY","DEDICATED_DESKS","",700,1,700,1,10,10,"",""],
        [2,"","SEAT","MONTHLY","DEDICATED_DESKS","",680,1,680,1,8,8,"",""],
        [3,"","SEAT","MONTHLY","DEDICATED_DESKS","",650,1,650,1,12,12,"",""],
        [4,"","SEAT","MONTHLY","DEDICATED_DESKS","",570,1,570,1,15,15,"",""],
        [5,"","SEAT","MONTHLY","DEDICATED_DESKS","",700,1,700,1,10,10,"",""],
        [6,"","SEAT","MONTHLY","DEDICATED_DESKS","",600,1,600,1,9,9,"",""],
        ["","","","","","","","","","","","","",""],
        ["━━ ALL OTHER SHEET HEADERS (populate only for products your operator offers) ━━","","","",""],
        ["SHEET NAME","KEY COLUMNS","","",""],
        ["commercial_leasing_workspace","workspace_identifier · about · image_folder_url · typical_floorplate_area · building_grade · developer_partner · owner_partner · managing_partner · year_built · key_tenants · min_lock_in_months · security_deposit_lock_in_months · startTime · endTime · workDays · popularity_score","","",""],
        ["commercial_leasing_amenities","workspace_identifier · amenity_slug · is_amenity_paid · selected_details","","",""],
        ["commercial_leasing_inventories","workspace_identifier · monthly_rent_per_sqft · monthly_maintenance_charges_per_sqft · seatType","","",""],
        ["vo_workspace","workspace_identifier · about · property_type_enum · tags_enum · image_folder_url · popularity_score · display_name · shopify_handle · document_tat · allow_payments","","",""],
        ["vo_amenities","workspace_identifier · amenity_slug · amenity_description · is_amenity_paid · selected_details","","",""],
        ["vo_price_plans","workspace_identifier · payment_cycle_enum · plan_slug · price · discounted_price · assigned_seat","","",""],
        ["vo_add_ons","workspace_identifier · add_on_type_enum","","",""],
        ["vo_documents","workspace_identifier · doc_type · doc_category · draft_doc_url · original_doc_url","","",""],
        ["flexi_workspace","workspace_identifier · about · spaceType · space_category · wifiDetails_locationId · wifiDetails_group · workDays · startTime · endTime · image_folder_url · popularity_score","","",""],
        ["flexi_amenities","workspace_identifier · amenity_slug · amenity_description · is_amenity_paid · selected_details","","",""],
        ["flexi_price_plans","workspace_identifier · type · paymentCycle · count · capacity · minCount · pricePerSeat · rackPricePerSeat · image · externalInventoryId · externalBuildingId","","",""],
        ["meeting_room_workspace","workspace_identifier · about · popularity_score · allow_bookings · workDays · startTime · endTime","","",""],
        ["meeting_room_amenities","workspace_identifier · amenity_slug · amenity_description · is_amenity_paid · selected_details  ← only if NOT in Flexi","","",""],
        ["meeting_room_inventories","workspace_identifier · capacity · rack_price_per_hour · price_per_hour · room_name · floor_number · usecases · equipments · allow_bookings · image_folder_url","","",""],
        ["managed_office_workspace","workspace_identifier · about · workspaceFloors · workDays · startTime · endTime · image_folder_url · popularity_score · centre_type · min_lockin_period_in_months · min_number_of_seats","","",""],
        ["managed_office_amenities","workspace_identifier · amenity_slug · amenity_description · is_amenity_paid · selected_details","","",""],
        ["managed_office_inventories","workspace_identifier · description · unit · paymentCycle · seatType · amount · imageUrl","","",""],
        ["event_space_workspace","workspace_identifier · about · popularity_score · byob_catering_available · inhouse_catering_available · liquor_license_available · byob_catering_desc · inhouse_catering_desc · liquor_license_desc","","",""],
        ["event_space_amenities","workspace_identifier · amenity_slug · amenity_description · is_amenity_paid · selected_details  ← only if NOT in Flexi","","",""],
        ["event_space_inventories","workspace_identifier · capacity · venue_type · area_in_sqft · price_per_hour · rack_price_per_hour · floor_number · seating_options · usecases · equipments · HVAC fields · image_folder_url","","",""],
    ]


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    debug = os.environ.get("FLASK_DEBUG", "1") == "1"
    app.run(debug=debug, port=port, host="0.0.0.0", threaded=True)
