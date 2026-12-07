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
OUT_PATH = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Solanum virginianum\261207\media\solanum_virginianum_global_map.png"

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
primary_native = []      # Indian Subcontinent & Middle East/Arabia (PAK, IND, BGD, LKA, NPL, AFG, IRN, OMN, YEM, SAU)
southeast_asia = []      # Indochina & Malesia (MMR, THA, VNM, KHM, LAO, MYS, IDN, CHN)
naturalized_patches = [] # Naturalized / introduced belts (AUS, ETH, KEN, TZA, MDG, USA, MEX)

for feat in geojson['features']:
    iso = feat['properties'].get('ISO3166-1-Alpha-3', '')
    polys = extract_polygons(feat['geometry'])
    for poly in polys:
        arr = np.array(poly)
        patch = MplPolygon(arr, closed=True)
        if iso in ['IND', 'PAK', 'BGD', 'LKA', 'NPL', 'AFG', 'IRN', 'OMN', 'YEM', 'SAU']:
            primary_native.append(patch)
        elif iso in ['MMR', 'THA', 'VNM', 'KHM', 'LAO', 'MYS', 'IDN', 'CHN']:
            southeast_asia.append(patch)
        elif iso in ['AUS', 'KEN', 'TZA', 'ETH', 'MDG', 'USA', 'MEX']:
            naturalized_patches.append(patch)
        else:
            default_patches.append(patch)

pc_default = PatchCollection(default_patches, facecolor='#EAECEE', edgecolor='#BDC3C7', linewidth=0.5, zorder=2)
ax.add_collection(pc_default)

pc_naturalized = PatchCollection(naturalized_patches, facecolor='#FCF3CF', edgecolor='#F39C12', linewidth=0.8, alpha=0.85, zorder=3)
ax.add_collection(pc_naturalized)

pc_sea = PatchCollection(southeast_asia, facecolor='#A9DFBF', edgecolor='#1E8449', linewidth=1.0, zorder=4)
ax.add_collection(pc_sea)

pc_native = PatchCollection(primary_native, facecolor='#196F3D', edgecolor='#0E4B25', linewidth=1.4, zorder=5)
ax.add_collection(pc_native)

ax.set_xlim(-30, 155)
ax.set_ylim(-40, 55)

for lat in [-30, -23.5, 0, 23.5, 30, 40]:
    style = ':' if abs(lat) == 23.5 or lat == 0 else '--'
    col = '#D35400' if abs(lat) == 23.5 else ('#2980B9' if lat == 0 else '#BDC3C7')
    lw = 1.0 if abs(lat) == 23.5 or lat == 0 else 0.5
    ax.axhline(lat, color=col, linestyle=style, linewidth=lw, alpha=0.6, zorder=1)

for lon in [-20, 0, 20, 40, 60, 80, 100, 120, 140]:
    ax.axvline(lon, color='#BDC3C7', linestyle='--', linewidth=0.5, alpha=0.6, zorder=1)

ax.annotate('Core Native Range / اصل بومی مسکن\n(Indo-Pak, Iran, Arabian Peninsula)\nPakistan, India, Sri Lanka, Nepal, Oman',
            xy=(72, 24), xytext=(38, 42),
            arrowprops=dict(arrowstyle="->", color='#0E4B25', lw=1.5),
            fontsize=10, fontweight='bold', color='#0E4B25',
            bbox=dict(boxstyle="round,pad=0.4", fc="#E8F8F5", ec="#196F3D", lw=1.2), zorder=8)

ax.annotate('Southeast & East Asian Belt\nجنوب مشرقی ایشیا (میانمار، تھائی لینڈ، چین)',
            xy=(104, 18), xytext=(110, 32),
            arrowprops=dict(arrowstyle="->", color='#1E8449', lw=1.3),
            fontsize=9.5, fontweight='bold', color='#1E8449',
            bbox=dict(boxstyle="round,pad=0.4", fc="#EAFAF1", ec="#27AE60", lw=1), zorder=8)

ax.annotate('Naturalized Arid & Tropical Belts\nآسٹریلیا و مشرقی افریقہ',
            xy=(133, -24), xytext=(85, -30),
            arrowprops=dict(arrowstyle="->", color='#D35400', lw=1.2),
            fontsize=9, fontweight='bold', color='#B9770E',
            bbox=dict(boxstyle="round,pad=0.3", fc="#FEF9E7", ec="#F39C12", lw=0.9), zorder=8)

title_box = patches.Rectangle((-26, 40), 62, 12, linewidth=1.5, edgecolor='#1B5E20', facecolor='#FFFFFF', zorder=9, alpha=0.95)
ax.add_patch(title_box)
ax.text(-23, 48, "Solanum virginianum L. (کنڈیاری / بھٹ کٹائی) — عالمی جغرافیائی تقسیم", fontsize=12.5, fontweight='bold', color='#1B5E20', zorder=10)
ax.text(-23, 44, "Phytogeographical Distribution & Semi-Arid Habitat Map", fontsize=10, fontweight='semibold', color='#2C3E50', zorder=10)
ax.text(-23, 41.5, "UniTib Botanical Research & GIS Cartography (300 DPI Standard)", fontsize=8.5, color='#7F8C8D', zorder=10)

legend_box = patches.Rectangle((-26, -36), 62, 22, linewidth=1.2, edgecolor='#BDC3C7', facecolor='#FFFFFF', zorder=9, alpha=0.95)
ax.add_patch(legend_box)
ax.text(-23, -17.5, "علاماتِ نقشہ (Map Legend)", fontsize=11, fontweight='bold', color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((-23, -22), 5, 2.5, facecolor='#196F3D', edgecolor='#0E4B25', zorder=10))
ax.text(-16, -21, "بومی مسکن (Primary Native Habitat: Indo-Pak, Iran, Arabia)", fontsize=9, color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((-23, -26), 5, 2.5, facecolor='#A9DFBF', edgecolor='#1E8449', zorder=10))
ax.text(-16, -25, "مشرقی و جنوب مشرقی ایشیائی پھیلاؤ (SE & East Asia)", fontsize=9, color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((-23, -30), 5, 2.5, facecolor='#FCF3CF', edgecolor='#F39C12', zorder=10))
ax.text(-16, -29, "قدرتی آباد شدہ خطے (Naturalized: Australia, East Africa)", fontsize=9, color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((-23, -34), 5, 2.5, facecolor='#EAECEE', edgecolor='#BDC3C7', zorder=10))
ax.text(-16, -33, "غیر بومی خطے (Non-Native Regions)", fontsize=9, color='#7F8C8D', zorder=10)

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
