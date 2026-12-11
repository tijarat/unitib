# -*- coding: utf-8 -*-
import json
from pathlib import Path
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.patches import Polygon as MplPolygon
from matplotlib.collections import PatchCollection
import numpy as np
from PIL import Image

plt.rcParams['font.sans-serif'] = ['Segoe UI', 'Calibri', 'Arial', 'Tahoma']
plt.rcParams['font.family'] = 'sans-serif'

GEOJSON_PATH = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\real_world_countries.geojson"
OUT_DIR = Path(r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\elwendia-persica\261211\media")
OUT_PNG = OUT_DIR / "elwendia_persica_global_map.png"

with open(GEOJSON_PATH, 'r', encoding='utf-8') as f:
    geojson = json.load(f)

fig, ax = plt.subplots(figsize=(14, 8.2), dpi=300)
fig.patch.set_facecolor('#F8F9FA')
ax.set_facecolor('#B9D7EA')

def extract_polygons(geom):
    coords_list = []
    if geom['type'] == 'Polygon':
        coords_list.append(geom['coordinates'][0])
    elif geom['type'] == 'MultiPolygon':
        for poly in geom['coordinates']:
            coords_list.append(poly[0])
    return coords_list

default_patches = []
core_native = []
commercial_belt = []

CORE_NATIVE_ISO = {'IRN', 'AFG', 'TJK', 'UZB', 'PAK'}
COMMERCIAL_ISO = {'IND', 'KGZ', 'TKM', 'ARE', 'SAU', 'OMN', 'IRQ', 'TUR', 'CHN', 'EGY'}

for feat in geojson['features']:
    iso = feat['properties'].get('ISO3166-1-Alpha-3', '')
    polys = extract_polygons(feat['geometry'])
    for poly in polys:
        arr = np.array(poly)
        patch = MplPolygon(arr, closed=True)
        if iso in CORE_NATIVE_ISO:
            core_native.append(patch)
        elif iso in COMMERCIAL_ISO:
            commercial_belt.append(patch)
        else:
            default_patches.append(patch)

ax.add_collection(PatchCollection(default_patches, facecolor='#F2F4F4', edgecolor='#566573', linewidth=0.8, zorder=2))
ax.add_collection(PatchCollection(commercial_belt, facecolor='#A9DFBF', edgecolor='#145A32', linewidth=0.95, zorder=3))
ax.add_collection(PatchCollection(core_native, facecolor='#F5B7B1', edgecolor='#922B21', linewidth=1.15, zorder=4))

ax.set_xlim(25, 105)
ax.set_ylim(5, 48)

for lat in [15, 23.5, 30, 36, 42]:
    style = ':' if lat == 23.5 else '--'
    col = '#D35400' if lat == 23.5 else '#95A5A6'
    ax.axhline(lat, color=col, linestyle=style, linewidth=0.7, alpha=0.55, zorder=1)

ax.annotate('Core Wild Alpine Habitat\nPakistan (Gilgit-Baltistan, Chitral, Swat),\nAfghanistan, Iran & Pamir-Tian Shan\n(اصل کوہستانی مسکن)',
            xy=(72.5, 35.8), xytext=(76, 41.5),
            arrowprops=dict(arrowstyle="->", color='#922B21', lw=1.6),
            fontsize=10.0, fontweight='bold', color='#922B21',
            bbox=dict(boxstyle="round,pad=0.35", fc="#FFFFFF", ec="#922B21", lw=1.2), zorder=8)

ax.annotate('Iranian Plateau & Khorasan\n(زیرا سیاہ / کمون کرمانی کا قدیم مرکز)',
            xy=(56, 32), xytext=(30, 35),
            arrowprops=dict(arrowstyle="->", color='#922B21', lw=1.4),
            fontsize=9.5, fontweight='bold', color='#922B21',
            bbox=dict(boxstyle="round,pad=0.35", fc="#FFFFFF", ec="#922B21", lw=1.1), zorder=8)

ax.annotate('Major Commercial & Spice Trade Belt\nKashmir, Himachal (India), Gulf & Turkey\n(بڑے تجارتی و استعمال کے خطے)',
            xy=(77, 27), xytext=(73, 12),
            arrowprops=dict(arrowstyle="->", color='#145A32', lw=1.5),
            fontsize=9.5, fontweight='bold', color='#145A32',
            bbox=dict(boxstyle="round,pad=0.35", fc="#FFFFFF", ec="#145A32", lw=1.1), zorder=8)

title_box = patches.Rectangle((26.5, 40.5), 42, 6.2, linewidth=1.4, edgecolor='#1B5E20', facecolor='#FFFFFF', zorder=9, alpha=0.96)
ax.add_patch(title_box)
ax.text(27.8, 44.8, "Elwendia persica (Boiss.) Pimenov & Kljuykov (کالا زیرہ / شاہی زیرہ)", fontsize=11.8, fontweight='bold', color='#1B5E20', zorder=10)
ax.text(27.8, 42.6, "Phytogeographical Distribution & Alpine Habitat Map (syn. Bunium persicum)", fontsize=9.2, fontweight='semibold', color='#2C3E50', zorder=10)
ax.text(27.8, 41.0, "UniTib Botanical Research & GIS Cartography (300 DPI Standard)", fontsize=8.0, color='#7F8C8D', zorder=10)

legend_box = patches.Rectangle((26.5, 6.8), 38, 8.2, linewidth=1.1, edgecolor='#566573', facecolor='#FFFFFF', zorder=9, alpha=0.96)
ax.add_patch(legend_box)
ax.add_patch(patches.Rectangle((27.8, 12.4), 3.0, 1.3, facecolor='#F5B7B1', edgecolor='#922B21', zorder=10))
ax.text(31.8, 12.6, "Core Wild Native Zone (Pakistan GB/KP, Iran, Afghanistan, Central Asia)", fontsize=8.3, fontweight='bold', color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((27.8, 10.0), 3.0, 1.3, facecolor='#A9DFBF', edgecolor='#145A32', zorder=10))
ax.text(31.8, 10.2, "Secondary Habitat & Major Spice Trade Belt (NW India, Gulf, Turkey)", fontsize=8.3, fontweight='bold', color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((27.8, 7.6), 3.0, 1.3, facecolor='#F2F4F4', edgecolor='#566573', zorder=10))
ax.text(31.8, 7.8, "Non-Native / Surrounding Regions", fontsize=8.3, color='#566573', zorder=10)

ax.set_xlabel("Longitude (°E)", fontsize=9.5, color='#34495E')
ax.set_ylabel("Latitude (°N)", fontsize=9.5, color='#34495E')
ax.tick_params(colors='#34495E', labelsize=8.5)

plt.tight_layout()
plt.savefig(OUT_PNG, dpi=300, bbox_inches='tight')
plt.close(fig)

img = Image.open(OUT_PNG).convert('RGB')
img.save(OUT_DIR / "elwendia_persica_global_map.jpg", "JPEG", quality=92)
img.save(OUT_DIR / "elwendia_persica_global_map.webp", "WEBP", quality=92)
print("Real GIS map generated successfully:", OUT_PNG)
