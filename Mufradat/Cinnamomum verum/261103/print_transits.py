# -*- coding: utf-8 -*-
import ephem, math
from calc_astrology import get_pos, get_lahiri_ayanamsha, planets, asc_sign_idx, natal_data

def compute_transit(year, month):
    obs = ephem.Observer()
    obs.lat = '32.278'
    obs.lon = '71.365'
    obs.date = f'{year}/{month}/15 12:00:00'
    ay = get_lahiri_ayanamsha(year, month)
    print(f"\n=== TRANSIT PLANETARY POSITIONS (November {year}) ===")
    for name, p in planets.items():
        res = get_pos(p, obs, ay)
        house_lagna = ((res['sign_idx'] - (asc_sign_idx + 1)) % 12) + 1
        house_moon = ((res['sign_idx'] - natal_data['Moon']['sign_idx']) % 12) + 1
        print(f"{name:8}: {res['sign']:10} {res['deg_in_sign']:5.1f} deg | From Lagna (Aries): H{house_lagna:<2} | From Moon (Taurus): H{house_moon:<2}")

compute_transit(2024, 11)
compute_transit(2026, 11)
