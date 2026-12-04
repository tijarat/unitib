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
OUT_PATH = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Syzygium cumini\261128\media\syzygium_cumini_global_map.png"

with open(GEOJSON_PATH, 'r', encoding='utf-8') as f:
    geojson = json.load(f)

fig, ax = plt.subplots(figsize=(16, 9.8), dpi=300)
fig.patch.set_facecolor('#F8F9FA')
ax.set_facecolor('#EBF5FB')  # Light clean oceanic tone

def extract_polygons(geom):
    coords_list = []
    if geom['type'] == 'Polygon':
        coords_list.append(geom['coordinates'][0])
    elif geom['type'] == 'MultiPolygon':
        for poly in geom['coordinates']:
            coords_list.append(poly[0])
    return coords_list

default_patches = []
primary_native = []      # Indian Subcontinent (PAK, IND, BGD, LKA, NPL)
southeast_asia = []      # Indochina & Malesia (MMR, THA, VNM, KHM, LAO, MYS, IDN, PHL)
naturalized_patches = [] # Naturalized tropical zones (AUS, KEN, TZA, UGA, MDG, BRA)

for feat in geojson['features']:
    iso = feat['properties'].get('ISO3166-1-Alpha-3', '')
    polys = extract_polygons(feat['geometry'])
    for poly in polys:
        arr = np.array(poly)
        patch = MplPolygon(arr, closed=True)
        if iso in ['IND', 'PAK', 'BGD', 'LKA', 'NPL']:
            primary_native.append(patch)
        elif iso in ['MMR', 'THA', 'VNM', 'KHM', 'LAO', 'MYS', 'IDN', 'PHL']:
            southeast_asia.append(patch)
        elif iso in ['AUS', 'KEN', 'TZA', 'UGA', 'MDG', 'BRA']:
            naturalized_patches.append(patch)
        else:
            default_patches.append(patch)

# Base World
pc_default = PatchCollection(default_patches, facecolor='#EAECEE', edgecolor='#BDC3C7', linewidth=0.5, zorder=2)
ax.add_collection(pc_default)

# Naturalized Tropical Regions
pc_naturalized = PatchCollection(naturalized_patches, facecolor='#FCF3CF', edgecolor='#F39C12', linewidth=0.8, alpha=0.85, zorder=3)
ax.add_collection(pc_naturalized)

# Southeast Asian Belt
pc_sea = PatchCollection(southeast_asia, facecolor='#A9DFBF', edgecolor='#1E8449', linewidth=1.0, zorder=4)
ax.add_collection(pc_sea)

# Core Native Indian Subcontinent
pc_native = PatchCollection(primary_native, facecolor='#196F3D', edgecolor='#0E4B25', linewidth=1.4, zorder=5)
ax.add_collection(pc_native)

# Map extent focused on Old World Tropics and naturalized belts
ax.set_xlim(-40, 160)
ax.set_ylim(-40, 50)

# Graticules
for lat in [-30, -23.5, 0, 23.5, 30, 40]:
    style = ':' if abs(lat) == 23.5 or lat == 0 else '--'
    col = '#D35400' if abs(lat) == 23.5 else ('#2980B9' if lat == 0 else '#BDC3C7')
    lw = 1.0 if abs(lat) == 23.5 or lat == 0 else 0.5
    ax.axhline(lat, color=col, linestyle=style, linewidth=lw, alpha=0.6, zorder=1)

for lon in [-20, 0, 20, 40, 60, 80, 100, 120, 140]:
    ax.axvline(lon, color='#BDC3C7', linestyle='--', linewidth=0.5, alpha=0.6, zorder=1)

# Annotations & Callouts
ax.annotate('Core Native Center / اصل بومی مسکن\n(Indo-Pak Subcontinent)\nIndia, Pakistan, Bangladesh, Sri Lanka',
            xy=(78, 22), xytext=(45, 38),
            arrowprops=dict(arrowstyle="->", color='#0E4B25', lw=1.5),
            fontsize=10, fontweight='bold', color='#0E4B25',
            bbox=dict(boxstyle="round,pad=0.4", fc="#E8F8F5", ec="#196F3D", lw=1.2), zorder=8)

ax.annotate('Southeast Asian Natural Range\nمیانمار، تھائی لینڈ، ملائیشیا، انڈونیشیا',
            xy=(105, 12), xytext=(115, 28),
            arrowprops=dict(arrowstyle="->", color='#1E8449', lw=1.3),
            fontsize=9.5, fontweight='bold', color='#1E8449',
            bbox=dict(boxstyle="round,pad=0.4", fc="#EAFAF1", ec="#27AE60", lw=1), zorder=8)

ax.annotate('Naturalized African Belt\nمشرقی افریقہ (کینیا، تنزانیہ، مڈغاسکر)',
            xy=(37, -3), xytext=(10, -22),
            arrowprops=dict(arrowstyle="->", color='#D35400', lw=1.2),
            fontsize=9, fontweight='bold', color='#B9770E',
            bbox=dict(boxstyle="round,pad=0.3", fc="#FEF9E7", ec="#F39C12", lw=0.9), zorder=8)

# Title Header Card
title_box = patches.Rectangle((-35, 36), 72, 12, linewidth=1.5, edgecolor='#1B5E20', facecolor='#FFFFFF', zorder=9, alpha=0.95)
ax.add_patch(title_box)
ax.text(-32, 44, "Syzygium cumini (L.) Skeels — عالمی نباتاتی و جغرافیائی تقسیم", fontsize=13, fontweight='bold', color='#1B5E20', zorder=10)
ax.text(-32, 40, "Phytogeographical Distribution & Commercial Cultivation Map", fontsize=10.5, fontweight='semibold', color='#2C3E50', zorder=10)
ax.text(-32, 37.5, "UniTib Botanical Research & GIS Cartography (300 DPI Standard)", fontsize=8.5, color='#7F8C8D', zorder=10)

# Legend Card
legend_box = patches.Rectangle((-35, -36), 65, 22, linewidth=1.2, edgecolor='#BDC3C7', facecolor='#FFFFFF', zorder=9, alpha=0.95)
ax.add_patch(legend_box)
ax.text(-32, -17.5, "علاماتِ نقشہ (Map Legend)", fontsize=11, fontweight='bold', color='#2C3E50', zorder=10)

# Legend items
ax.add_patch(patches.Rectangle((-32, -22), 5, 2.5, facecolor='#196F3D', edgecolor='#0E4B25', zorder=10))
ax.text(-25, -21, "بومی مسکن و اصل مرکز (Primary Native Habitat: Indo-Pak)", fontsize=9, color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((-32, -26), 5, 2.5, facecolor='#A9DFBF', edgecolor='#1E8449', zorder=10))
ax.text(-25, -25, "جنوب مشرقی ایشیائی پھیلاؤ (Southeast Asian Secondary Belt)", fontsize=9, color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((-32, -30), 5, 2.5, facecolor='#FCF3CF', edgecolor='#F39C12', zorder=10))
ax.text(-25, -29, "قدرتی آباد شدہ حاری خطے (Naturalized Tropical Belts: Africa, Brazil, Australia)", fontsize=9, color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((-32, -34), 5, 2.5, facecolor='#EAECEE', edgecolor='#BDC3C7', zorder=10))
ax.text(-25, -33, "غیر متعلقہ / غیر بومی خطے (Non-Native / Non-Habited Regions)", fontsize=9, color='#7F8C8D', zorder=10)

ax.set_xticks([])
ax.set_yticks([])
for spine in ax.spines.values():
    spine.set_edgecolor('#BDC3C7')
    spine.set_linewidth(1.2)

plt.tight_layout()
os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
plt.savefig(OUT_PATH, dpi=300, facecolor=fig.get_facecolor(), bbox_inches='tight')
plt.close()
print("Map generated successfully at:", OUT_PATH)
