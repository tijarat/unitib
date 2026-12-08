# -*- coding: utf-8 -*-
import json
import os
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.patches import Polygon as MplPolygon
from matplotlib.collections import PatchCollection
import numpy as np

plt.rcParams['font.sans-serif'] = ['Segoe UI', 'Calibri', 'Arial', 'Tahoma']
plt.rcParams['font.family'] = 'sans-serif'

GEOJSON_PATH = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\real_world_countries.geojson"
OUT_PATH = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Chenopodium album\261208\media\chenopodium_album_global_map.png"

with open(GEOJSON_PATH, 'r', encoding='utf-8') as f:
    geojson = json.load(f)

fig, ax = plt.subplots(figsize=(16, 9.8), dpi=300)
fig.patch.set_facecolor('#F8F9FA')
ax.set_facecolor('#EBF5FB')

def extract_polygons(geom):
    coords_list = []
    if geom['type'] == 'Polygon':
        coords_list.append(geom['coordinates'][0])
    elif geom['type'] == 'MultiPolygon':
        for poly in geom['coordinates']:
            coords_list.append(poly[0])
    return coords_list

default_patches = []
eurasia_native = []      # Native Eurasia & South Asia (PAK, IND, NPL, AFG, IRN, CHN, DEU, FRA, GBR, ITA, ESP, RUS, TUR, KAZ, UZB)
naturalized_patches = [] # Naturalized Americas, Australia, Africa (USA, CAN, MEX, AUS, ZAF, EGY, MAR, ARG, BRA)
quinoa_andes = []        # Andean C. quinoa origin for comparison (PER, BOL, ECU, CHL)

for feat in geojson['features']:
    iso = feat['properties'].get('ISO3166-1-Alpha-3', '')
    polys = extract_polygons(feat['geometry'])
    for poly in polys:
        arr = np.array(poly)
        patch = MplPolygon(arr, closed=True)
        if iso in ['PAK', 'IND', 'NPL', 'AFG', 'IRN', 'CHN', 'DEU', 'FRA', 'GBR', 'ITA', 'ESP', 'RUS', 'TUR', 'KAZ', 'UZB', 'POL', 'UKR', 'ROU', 'GRC']:
            eurasia_native.append(patch)
        elif iso in ['PER', 'BOL', 'ECU', 'CHL']:
            quinoa_andes.append(patch)
        elif iso in ['USA', 'CAN', 'MEX', 'AUS', 'NZL', 'ZAF', 'EGY', 'MAR', 'ARG', 'BRA', 'JPN', 'KOR']:
            naturalized_patches.append(patch)
        else:
            default_patches.append(patch)

ax.add_collection(PatchCollection(default_patches, facecolor='#EAECEE', edgecolor='#BDC3C7', linewidth=0.45, zorder=2))
ax.add_collection(PatchCollection(naturalized_patches, facecolor='#A9DFBF', edgecolor='#1E8449', linewidth=0.75, zorder=3))
ax.add_collection(PatchCollection(quinoa_andes, facecolor='#FADBD8', edgecolor='#C0392B', linewidth=1.0, zorder=4))
ax.add_collection(PatchCollection(eurasia_native, facecolor='#196F3D', edgecolor='#0E4B25', linewidth=1.1, zorder=5))

ax.set_xlim(-140, 165)
ax.set_ylim(-55, 75)

for lat in [-40, -23.5, 0, 23.5, 40, 60]:
    style = ':' if abs(lat) == 23.5 or lat == 0 else '--'
    col = '#D35400' if abs(lat) == 23.5 else ('#2980B9' if lat == 0 else '#BDC3C7')
    lw = 0.9 if abs(lat) == 23.5 or lat == 0 else 0.5
    ax.axhline(lat, color=col, linestyle=style, linewidth=lw, alpha=0.6, zorder=1)

ax.annotate('Core Native Eurasian & Indo-Pak Belt\nاصل بومی و روایتی کاشتی خطہ\n(Pakistan, India, Iran, Europe, China)',
            xy=(72, 32), xytext=(42, 58),
            arrowprops=dict(arrowstyle="->", color='#0E4B25', lw=1.5),
            fontsize=9.5, fontweight='bold', color='#0E4B25',
            bbox=dict(boxstyle="round,pad=0.35", fc="#E8F8F5", ec="#196F3D", lw=1.2), zorder=8)

ax.annotate('Cosmopolitan Naturalized Range\nعالمی آباد شدہ خطے\n(North America, Australia, South Africa)',
            xy=(-98, 40), xytext=(-132, 12),
            arrowprops=dict(arrowstyle="->", color='#1E8449', lw=1.3),
            fontsize=9, fontweight='bold', color='#1E8449',
            bbox=dict(boxstyle="round,pad=0.35", fc="#EAFAF1", ec="#27AE60", lw=1), zorder=8)

ax.annotate('Andean C. quinoa Origin (Comparison)\nکوئنوا کا بومی خطہ (پیرو، بولیویا)',
            xy=(-68, -16), xytext=(-125, -36),
            arrowprops=dict(arrowstyle="->", color='#C0392B', lw=1.2),
            fontsize=8.8, fontweight='bold', color='#922B21',
            bbox=dict(boxstyle="round,pad=0.3", fc="#FDEDEC", ec="#C0392B", lw=0.9), zorder=8)

title_box = patches.Rectangle((-136, 56), 115, 16, linewidth=1.5, edgecolor='#1B5E20', facecolor='#FFFFFF', zorder=9, alpha=0.95)
ax.add_patch(title_box)
ax.text(-132, 67, "Chenopodium album L. (باتھو / بتھوا) — عالمی نباتاتی و جغرافیائی تقسیم", fontsize=12.5, fontweight='bold', color='#1B5E20', zorder=10)
ax.text(-132, 62, "Phytogeographical Distribution vs. Andean C. quinoa", fontsize=10, fontweight='semibold', color='#2C3E50', zorder=10)
ax.text(-132, 58, "UniTib Botanical Research & GIS Cartography (300 DPI Standard)", fontsize=8.5, color='#7F8C8D', zorder=10)

legend_box = patches.Rectangle((35, -52), 125, 28, linewidth=1.2, edgecolor='#BDC3C7', facecolor='#FFFFFF', zorder=9, alpha=0.95)
ax.add_patch(legend_box)
ax.text(40, -28, "علاماتِ نقشہ (Map Legend)", fontsize=10.5, fontweight='bold', color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((40, -34), 7, 3.2, facecolor='#196F3D', edgecolor='#0E4B25', zorder=10))
ax.text(50, -32.8, "بومی یوریشیائی و برصغیری مسکن (Native Eurasia & Indo-Pak)", fontsize=8.8, color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((40, -40), 7, 3.2, facecolor='#A9DFBF', edgecolor='#1E8449', zorder=10))
ax.text(50, -38.8, "عالمی آباد شدہ خطے (Naturalized Cosmopolitan Range)", fontsize=8.8, color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((40, -46), 7, 3.2, facecolor='#FADBD8', edgecolor='#C0392B', zorder=10))
ax.text(50, -44.8, "مشابہ نوع کوئنوا کا بومی خطہ (Andean C. quinoa Origin)", fontsize=8.8, color='#922B21', zorder=10)

ax.set_xticks([])
ax.set_yticks([])
for spine in ax.spines.values():
    spine.set_edgecolor('#BDC3C7')
    spine.set_linewidth(1.2)

plt.tight_layout()
os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
plt.savefig(OUT_PATH, dpi=300, facecolor=fig.get_facecolor(), bbox_inches='tight')
plt.close()
print("Map generated successfully:", OUT_PATH)
