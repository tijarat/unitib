# -*- coding: utf-8 -*-
import ephem
import math
from datetime import datetime

# Piplan, Mianwali: 32° 16' N, 71° 22' E
lat = '32.278'
lon = '71.365'

# Birth: 15 May 1980 at 03:50 AM PKT (UTC+5) -> 14 May 1980 at 22:50:00 UTC
# In ephem date: 1980/5/14 22:50:00
birth_utc = '1980/5/14 22:50:00'

obs = ephem.Observer()
obs.lat = lat
obs.lon = lon
obs.date = birth_utc

# Lahiri Ayanamsha for May 1980:
# Around 23° 35' (approx 23.58°)
# Formula for Lahiri Ayanamsha: 23.85° in 2000, rate = 50.29" per year
# 1980 is 20 years before 2000 -> 23.85 - (20 * 50.29 / 3600) = 23.57°
def get_lahiri_ayanamsha(year, month):
    # Standard approximation
    t = (year + (month - 1)/12.0 - 2000.0)
    ayanamsha = 23.856 + (t * 50.29 / 3600.0)
    return ayanamsha

ayanamsha_1980 = get_lahiri_ayanamsha(1980, 5)
ayanamsha_2026 = get_lahiri_ayanamsha(2026, 11)

zodiac_signs = [
    "Aries", "Taurus", "Gemini", "Cancer",
    "Leo", "Virgo", "Libra", "Scorpio",
    "Sagittarius", "Capricorn", "Aquarius", "Pisces"
]

nakshatras = [
    ("Ashwini", "Ketu"), ("Bharani", "Venus"), ("Krittika", "Sun"),
    ("Rohini", "Moon"), ("Mrigashira", "Mars"), ("Ardra", "Rahu"),
    ("Punarvasu", "Jupiter"), ("Pushya", "Saturn"), ("Ashlesha", "Mercury"),
    ("Magha", "Ketu"), ("Purva Phalguni", "Venus"), ("Uttara Phalguni", "Sun"),
    ("Hasta", "Moon"), ("Chitra", "Mars"), ("Swati", "Rahu"),
    ("Vishakha", "Jupiter"), ("Anuradha", "Saturn"), ("Jyeshtha", "Mercury"),
    ("Mula", "Ketu"), ("Purva Ashadha", "Venus"), ("Uttara Ashadha", "Sun"),
    ("Shravana", "Moon"), ("Dhanishta", "Mars"), ("Shatabhisha", "Rahu"),
    ("Purva Bhadrapada", "Jupiter"), ("Uttara Bhadrapada", "Saturn"), ("Revati", "Mercury")
]

def to_dms(deg):
    d = int(deg)
    m = int((deg - d) * 60)
    s = int(((deg - d) * 60 - m) * 60)
    return f"{d}° {m}' {s}\""

def get_pos(body, obs, ayanamsha):
    body.compute(obs)
    # Ecliptic longitude
    ecl = ephem.Ecliptic(body)
    lon_deg = math.degrees(ecl.lon) % 360
    
    # Sidereal longitude
    sid_deg = (lon_deg - ayanamsha) % 360
    
    # Sign
    sign_idx = int(sid_deg // 30)
    deg_in_sign = sid_deg % 30
    
    # Nakshatra
    nak_idx = int(sid_deg // (360 / 27))
    nak_deg = sid_deg % (360 / 27)
    pada = int(nak_deg // (360 / 108)) + 1
    
    return {
        'trop_deg': lon_deg,
        'sid_deg': sid_deg,
        'sign': zodiac_signs[sign_idx],
        'sign_idx': sign_idx + 1,
        'deg_in_sign': deg_in_sign,
        'nakshatra': nakshatras[nak_idx][0],
        'nak_lord': nakshatras[nak_idx][1],
        'pada': pada
    }

# Compute Ascendant (Lagna)
# RAMC = Local Sidereal Time
sid_time = obs.sidereal_time() # in radians
eps = 23.4392911 * math.pi / 180 # obliquity
# Ascendant formula
# tan(Asc) = -cos(RAMC) / (sin(RAMC)*cos(eps) + tan(lat)*sin(eps))
ramc = float(sid_time)
lat_rad = float(obs.lat)
y = math.cos(ramc)
x = -(math.sin(ramc) * math.cos(eps) + math.tan(lat_rad) * math.sin(eps))
asc_rad = math.atan2(y, x)
asc_deg = math.degrees(asc_rad) % 360
# Correction for quadrant
asc_sid = (asc_deg - ayanamsha_1980) % 360
asc_sign_idx = int(asc_sid // 30)
asc_deg_in_sign = asc_sid % 30

planets = {
    'Sun': ephem.Sun(),
    'Moon': ephem.Moon(),
    'Mars': ephem.Mars(),
    'Mercury': ephem.Mercury(),
    'Jupiter': ephem.Jupiter(),
    'Venus': ephem.Venus(),
    'Saturn': ephem.Saturn()
}

print("=== NATAL CHART (15 May 1980, 03:50 AM PKT, Piplan) ===")
print(f"Ayanamsha (Lahiri): {to_dms(ayanamsha_1980)}")
print(f"Ascendant (Lagna): {zodiac_signs[asc_sign_idx]} at {to_dms(asc_deg_in_sign)} (House 1)")

natal_data = {}
for name, p in planets.items():
    res = get_pos(p, obs, ayanamsha_1980)
    natal_data[name] = res
    house = ((res['sign_idx'] - (asc_sign_idx + 1)) % 12) + 1
    print(f"{name:8}: {res['sign']} {to_dms(res['deg_in_sign'])} | House {house} | Nakshatra: {res['nakshatra']} (Pada {res['pada']})")

# Transits for November 2026
obs_transit = ephem.Observer()
obs_transit.lat = lat
obs_transit.lon = lon
obs_transit.date = '2026/11/15 12:00:00' # Mid November 2026

print("\n=== TRANSIT PLANETARY POSITIONS (November 2026) ===")
transit_data = {}
for name, p in planets.items():
    res = get_pos(p, obs_transit, ayanamsha_2026)
    transit_data[name] = res
    house_from_lagna = ((res['sign_idx'] - (asc_sign_idx + 1)) % 12) + 1
    house_from_moon = ((res['sign_idx'] - natal_data['Moon']['sign_idx']) % 12) + 1
    print(f"{name:8}: {res['sign']} {to_dms(res['deg_in_sign'])} | From Lagna: H{house_from_lagna} | From Moon: H{house_from_moon}")

# Also check Rahu/Ketu approximate positions (mean node)
# In 1980 May: Rahu was in Leo (Simha) ~ 4° Leo, Ketu in Aquarius ~ 4° Aquarius
# In Nov 2026: Rahu in Aquarius / Pisces, Ketu in Leo / Virgo
