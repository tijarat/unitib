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
OUT_DIR = Path(r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Amaranthus viridis\261208\media")
OUT_PNG = OUT_DIR / "amaranthus_viridis_global_map.png"

with open(GEOJSON_PATH, 'r', encoding='utf-8') as f:
    geojson = json.load(f)

fig, ax = plt.subplots(figsize=(16, 9.2), dpi=300)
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
native_americas = []
south_asia_core = []
pantropical_nat = []

NATIVE_ISO = {'MEX', 'GTM', 'HND', 'SLV', 'NIC', 'CRI', 'PAN', 'CUB', 'DOM', 'HTI', 'JAM', 'COL', 'VEN', 'ECU', 'PER', 'BRA', 'BOL', 'PRY', 'ARG', 'URY', 'GUY', 'SUR'}
SOUTH_ASIA_ISO = {'PAK', 'IND', 'BGD', 'NPL', 'LKA', 'BTN'}
PANTROPICAL_ISO = {
    'AFG', 'IRN', 'IRQ', 'SAU', 'YEM', 'OMN', 'ARE', 'EGY', 'SDN', 'ETH', 'KEN', 'TZA', 'UGA',
    'NGA', 'GHA', 'CMR', 'COD', 'AGO', 'ZMB', 'ZWE', 'MOZ', 'MDG', 'ZAF', 'MAR', 'DZA', 'TUN',
    'ESP', 'PRT', 'ITA', 'GRC', 'TUR', 'SYR', 'JOR', 'CHN', 'TWN', 'JPN', 'KOR', 'MMR', 'THA',
    'VNM', 'KHM', 'LAO', 'MYS', 'IDN', 'PHL', 'PNG', 'AUS', 'USA'
}

for feat in geojson['features']:
    iso = feat['properties'].get('ISO3166-1-Alpha-3', '')
    polys = extract_polygons(feat['geometry'])
    for poly in polys:
        arr = np.array(poly)
        patch = MplPolygon(arr, closed=True)
        if iso in SOUTH_ASIA_ISO:
            south_asia_core.append(patch)
        elif iso in NATIVE_ISO:
            native_americas.append(patch)
        elif iso in PANTROPICAL_ISO:
            pantropical_nat.append(patch)
        else:
            default_patches.append(patch)

ax.add_collection(PatchCollection(default_patches, facecolor='#EAECEE', edgecolor='#BDC3C7', linewidth=0.45, zorder=2))
ax.add_collection(PatchCollection(pantropical_nat, facecolor='#A9DFBF', edgecolor='#27AE60', linewidth=0.75, zorder=3))
ax.add_collection(PatchCollection(native_americas, facecolor='#5DADE2', edgecolor='#1B4F72', linewidth=0.85, zorder=4))
ax.add_collection(PatchCollection(south_asia_core, facecolor='#196F3D', edgecolor='#0E4B25', linewidth=1.25, zorder=5))

ax.set_xlim(-128, 158)
ax.set_ylim(-56, 65)

# Tropics & Equator lines
for lat in [-23.5, 0, 23.5]:
    style = '-' if lat == 0 else ':'
    col = '#95A5A6' if lat == 0 else '#D35400'
    ax.axhline(lat, color=col, linestyle=style, linewidth=0.75, alpha=0.55, zorder=1)

# Key Botanical Annotations
ax.annotate('Primary Market & Ethnobotanical Zone\nPakistan (Indus Basin, Punjab, Sindh, KP)\n& South Asia (سبز چولائی کا مرکزی خطہ)',
            xy=(71.5, 30.0), xytext=(82, 43),
            arrowprops=dict(arrowstyle="->", color='#0E4B25', lw=1.6),
            fontsize=9.2, fontweight='bold', color='#0E4B25',
            bbox=dict(boxstyle="round,pad=0.35", fc="#E8F8F5", ec="#196F3D", lw=1.2), zorder=8)

ax.annotate('Native Neotropical Origin\nTropical & Subtropical Americas\n(آبائی امریکی مسکن)',
            xy=(-62, -10), xytext=(-118, -38),
            arrowprops=dict(arrowstyle="->", color='#1B4F72', lw=1.5),
            fontsize=9.0, fontweight='bold', color='#1B4F72',
            bbox=dict(boxstyle="round,pad=0.35", fc="#EBF5FB", ec="#2874A6", lw=1.1), zorder=8)

ax.annotate('Pantropical Naturalized & Cultivated Belt\nAfrica, Nile Basin, Middle East, SE Asia & Australia',
            xy=(31, 15), xytext=(-22, 46),
            arrowprops=dict(arrowstyle="->", color='#1E8449', lw=1.3),
            fontsize=8.8, fontweight='bold', color='#1E8449',
            bbox=dict(boxstyle="round,pad=0.35", fc="#EAFAF1", ec="#27AE60", lw=1.0), zorder=8)

# Title Box
title_box = patches.Rectangle((-124, 48.5), 96, 13.5, linewidth=1.4, edgecolor='#1B5E20', facecolor='#FFFFFF', zorder=9, alpha=0.95)
ax.add_patch(title_box)
ax.text(-121.5, 58.2, "Amaranthus viridis L. (سبز چولائی / بقلة اليمانية)", fontsize=12.5, fontweight='bold', color='#1B5E20', zorder=10)
ax.text(-121.5, 54.0, "Global Phytogeographical Distribution & Pantropical Naturalization Map", fontsize=9.8, fontweight='semibold', color='#2C3E50', zorder=10)
ax.text(-121.5, 50.2, "UniTib Botanical Research & GIS Cartography (300 DPI Standard)", fontsize=8.3, color='#7F8C8D', zorder=10)

# Legend Box
legend_box = patches.Rectangle((-124, -52), 112, 11.5, linewidth=1.1, edgecolor='#BDC3C7', facecolor='#FFFFFF', zorder=9, alpha=0.95)
ax.add_patch(legend_box)
ax.add_patch(patches.Rectangle((-121.5, -44.5), 6.5, 2.2, facecolor='#196F3D', edgecolor='#0E4B25', zorder=10))
ax.text(-113.0, -44.2, "Pakistan & South Asia (Primary Culinary/Unani Zone)", fontsize=8.4, color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((-121.5, -47.8), 6.5, 2.2, facecolor='#5DADE2', edgecolor='#1B4F72', zorder=10))
ax.text(-113.0, -47.5, "Native Range (Tropical & Subtropical Americas)", fontsize=8.4, color='#2C3E50', zorder=10)

ax.add_patch(patches.Rectangle((-121.5, -51.1), 6.5, 2.2, facecolor='#A9DFBF', edgecolor='#27AE60', zorder=10))
ax.text(-113.0, -50.8, "Pantropical Naturalized & Cultivated (Africa, Middle East, SE Asia, Australia)", fontsize=8.4, color='#2C3E50', zorder=10)

ax.set_xlabel("Longitude (°E / °W)", fontsize=9.5, color='#34495E')
ax.set_ylabel("Latitude (°N / °S)", fontsize=9.5, color='#34495E')
ax.tick_params(colors='#34495E', labelsize=8.5)

plt.tight_layout()
plt.savefig(OUT_PNG, dpi=300, bbox_inches='tight')
plt.close(fig)

img = Image.open(OUT_PNG).convert('RGB')
img.save(OUT_DIR / "amaranthus_viridis_global_map.jpg", "JPEG", quality=92)
img.save(OUT_DIR / "amaranthus_viridis_global_map.webp", "WEBP", quality=92)
print("Real GIS map generated successfully:", OUT_PNG)
