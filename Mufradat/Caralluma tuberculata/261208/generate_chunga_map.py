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
OUT_PATH = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Caralluma tuberculata\261208\media\caralluma_tuberculata_global_map.png"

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
core_native = []      # Pakistan & Afghanistan (PAK, AFG)
west_south_asia = []  # Iran, NW India, Oman, Yemen, Saudi Arabia (IRN, IND, OMN, YEM, SAU, ARE)

for feat in geojson['features']:
    iso = feat['properties'].get('ISO3166-1-Alpha-3', '')
    polys = extract_polygons(feat['geometry'])
    for poly in polys:
        arr = np.array(poly)
        patch = MplPolygon(arr, closed=True)
        if iso in ['PAK', 'AFG']:
            core_native.append(patch)
        elif iso in ['IRN', 'IND', 'OMN', 'YEM', 'SAU', 'ARE']:
            west_south_asia.append(patch)
        else:
            default_patches.append(patch)

ax.add_collection(PatchCollection(default_patches, facecolor='#EAECEE', edgecolor='#BDC3C7', linewidth=0.5, zorder=2))
ax.add_collection(PatchCollection(west_south_asia, facecolor='#A9DFBF', edgecolor='#1E8449', linewidth=0.95, zorder=3))
ax.add_collection(PatchCollection(core_native, facecolor='#196F3D', edgecolor='#0E4B25', linewidth=1.4, zorder=4))

ax.set_xlim(25, 100)
ax.set_ylim(5, 45)

for lat in [10, 20, 23.5, 30, 35, 40]:
    style = ':' if abs(lat) == 23.5 else '--'
    col = '#D35400' if abs(lat) == 23.5 else '#BDC3C7'
    lw = 0.9 if abs(lat) == 23.5 else 0.5
    ax.axhline(lat, color=col, linestyle=style, linewidth=lw, alpha=0.6, zorder=1)

ax.annotate('Core Distribution / اصل مسکن\nPakistan (KP, Salt Range, Balochistan)\n& Eastern Afghanistan',
            xy=(69, 31), xytext=(72, 38),
            arrowprops=dict(arrowstyle="->", color='#0E4B25', lw=1.6),
            fontsize=10, fontweight='bold', color='#0E4B25',
            bbox=dict(boxstyle="round,pad=0.35", fc="#E8F8F5", ec="#196F3D", lw=1.2), zorder=8)

ax.annotate('Arabian & Iranian Arid Belt\nایران، عرب و مغربی ہند کے خشک پہاڑ',
            xy=(54, 26), xytext=(30, 31),
            arrowprops=dict(arrowstyle="->", color='#1E8449', lw=1.3),
            fontsize=9.5, fontweight='bold', color='#1E8449',
            bbox=dict(boxstyle="round,pad=0.35", fc="#EAFAF1", ec="#27AE60", lw=1), zorder=8)

title_box = patches.Rectangle((27, 36.5), 37, 7, linewidth=1.5, edgecolor='#1B5E20', facecolor='#FFFFFF', zorder=9, alpha=0.95)
ax.add_patch(title_box)
ax.text(28.5, 41.5, "Caralluma tuberculata N.E.Br. (پہاڑی چونگاں / پمنکے)", fontsize=12.5, fontweight='bold', color='#1B5E20', zorder=10)
ax.text(28.5, 39.2, "Phytogeographical Distribution & Arid Rocky Habitat Map", fontsize=9.8, fontweight='semibold', color='#2C3E50', zorder=10)
ax.text(28.5, 37.3, "UniTib Botanical Research & GIS Cartography (300 DPI Standard)", fontsize=8.5, color='#7F8C8D', zorder=10)

legend_box = patches.Rectangle((27, 7), 40, 11, linewidth=1.2, edgecolor='#BDC3C7', facecolor='#FFFFFF', zorder=9, alpha=0.95)
ax.add_patch(legend_box)
ax.text(28.5, 16, "علاماتِ نقشہ (Map Legend)", fontsize=10.5, fontweight='bold', color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((28.5, 13), 3.5, 1.5, facecolor='#196F3D', edgecolor='#0E4B25', zorder=10))
ax.text(33.2, 13.3, "بومی و اصل مرکز (Pakistan & Afghanistan Rocky Hills)", fontsize=9, color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((28.5, 10.5), 3.5, 1.5, facecolor='#A9DFBF', edgecolor='#1E8449', zorder=10))
ax.text(33.2, 10.8, "ملحقہ خشک و نیم صحرائی خطے (Iran, Arabia, NW India)", fontsize=9, color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((28.5, 8), 3.5, 1.5, facecolor='#EAECEE', edgecolor='#BDC3C7', zorder=10))
ax.text(33.2, 8.3, "غیر متعلقہ خطے (Non-Native Regions)", fontsize=9, color='#7F8C8D', zorder=10)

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
