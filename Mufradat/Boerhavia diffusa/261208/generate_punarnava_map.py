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
OUT_PATH = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Boerhavia diffusa\261208\media\boerhavia_diffusa_global_map.png"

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
primary_native = []      # Indo-Pak & South Asia (PAK, IND, BGD, LKA, NPL)
pantropical_asia_af = [] # Tropical Africa, Arabia, SE Asia (SDN, ETH, KEN, TZA, NGA, EGY, SAU, YEM, MMR, THA, IDN, AUS)
neotropical_coccinea = [] # Americas / B. coccinea overlap (BRA, MEX, USA, COL, PER)

for feat in geojson['features']:
    iso = feat['properties'].get('ISO3166-1-Alpha-3', '')
    polys = extract_polygons(feat['geometry'])
    for poly in polys:
        arr = np.array(poly)
        patch = MplPolygon(arr, closed=True)
        if iso in ['PAK', 'IND', 'BGD', 'LKA', 'NPL']:
            primary_native.append(patch)
        elif iso in ['SDN', 'ETH', 'KEN', 'TZA', 'NGA', 'EGY', 'SAU', 'YEM', 'OMN', 'MMR', 'THA', 'IDN', 'PHL', 'AUS']:
            pantropical_asia_af.append(patch)
        elif iso in ['BRA', 'MEX', 'USA', 'COL', 'PER', 'VEN']:
            neotropical_coccinea.append(patch)
        else:
            default_patches.append(patch)

ax.add_collection(PatchCollection(default_patches, facecolor='#EAECEE', edgecolor='#BDC3C7', linewidth=0.45, zorder=2))
ax.add_collection(PatchCollection(neotropical_coccinea, facecolor='#FADBD8', edgecolor='#C0392B', linewidth=0.8, zorder=3))
ax.add_collection(PatchCollection(pantropical_asia_af, facecolor='#A9DFBF', edgecolor='#1E8449', linewidth=0.85, zorder=4))
ax.add_collection(PatchCollection(primary_native, facecolor='#196F3D', edgecolor='#0E4B25', linewidth=1.3, zorder=5))

ax.set_xlim(-125, 160)
ax.set_ylim(-45, 55)

for lat in [-30, -23.5, 0, 23.5, 30, 40]:
    style = ':' if abs(lat) == 23.5 or lat == 0 else '--'
    col = '#D35400' if abs(lat) == 23.5 else ('#2980B9' if lat == 0 else '#BDC3C7')
    lw = 0.9 if abs(lat) == 23.5 or lat == 0 else 0.5
    ax.axhline(lat, color=col, linestyle=style, linewidth=lw, alpha=0.6, zorder=1)

ax.annotate('Core Medicinal Center / اصل طبی و بومی مرکز\n(Pakistan, India, Sri Lanka, Nepal)\nPunjab, Sindh, Ganga Plains',
            xy=(75, 24), xytext=(42, 42),
            arrowprops=dict(arrowstyle="->", color='#0E4B25', lw=1.5),
            fontsize=9.5, fontweight='bold', color='#0E4B25',
            bbox=dict(boxstyle="round,pad=0.35", fc="#E8F8F5", ec="#196F3D", lw=1.2), zorder=8)

ax.annotate('Pantropical Old World Belt\nافریقہ، عرب، جنوب مشرقی ایشیا و آسٹریلیا',
            xy=(35, 10), xytext=(-10, -22),
            arrowprops=dict(arrowstyle="->", color='#1E8449', lw=1.3),
            fontsize=9, fontweight='bold', color='#1E8449',
            bbox=dict(boxstyle="round,pad=0.35", fc="#EAFAF1", ec="#27AE60", lw=1), zorder=8)

ax.annotate('Americas (B. diffusa & B. coccinea Zone)\nامریکہ و میکسیکو',
            xy=(-60, -10), xytext=(-118, -28),
            arrowprops=dict(arrowstyle="->", color='#C0392B', lw=1.2),
            fontsize=8.8, fontweight='bold', color='#922B21',
            bbox=dict(boxstyle="round,pad=0.3", fc="#FDEDEC", ec="#C0392B", lw=0.9), zorder=8)

title_box = patches.Rectangle((-120, 38), 115, 14, linewidth=1.5, edgecolor='#1B5E20', facecolor='#FFFFFF', zorder=9, alpha=0.95)
ax.add_patch(title_box)
ax.text(-116, 48, "Boerhavia diffusa L. (پنرنوا / گدہ پورنا) — عالمی جغرافیائی تقسیم", fontsize=12.5, fontweight='bold', color='#1B5E20', zorder=10)
ax.text(-116, 43.5, "Pantropical Distribution & Indo-Pak Medicinal Habitat Map", fontsize=10, fontweight='semibold', color='#2C3E50', zorder=10)
ax.text(-116, 40, "UniTib Botanical Research & GIS Cartography (300 DPI Standard)", fontsize=8.5, color='#7F8C8D', zorder=10)

legend_box = patches.Rectangle((35, -42), 120, 24, linewidth=1.2, edgecolor='#BDC3C7', facecolor='#FFFFFF', zorder=9, alpha=0.95)
ax.add_patch(legend_box)
ax.text(40, -21.5, "علاماتِ نقشہ (Map Legend)", fontsize=10.5, fontweight='bold', color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((40, -27), 7, 3, facecolor='#196F3D', edgecolor='#0E4B25', zorder=10))
ax.text(50, -25.8, "بومی و اصل طبی مرکز (Indo-Pak Subcontinent)", fontsize=8.8, color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((40, -32.5), 7, 3, facecolor='#A9DFBF', edgecolor='#1E8449', zorder=10))
ax.text(50, -31.3, "قدیم دنیا کے حاری خطے (Africa, Arabia, SE Asia, Australia)", fontsize=8.8, color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((40, -38), 7, 3, facecolor='#FADBD8', edgecolor='#C0392B', zorder=10))
ax.text(50, -36.8, "امریکی خطے (Neotropics / B. coccinea overlap)", fontsize=8.8, color='#922B21', zorder=10)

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
