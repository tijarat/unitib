# -*- coding: utf-8 -*-
import json
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.patches import Polygon as MplPolygon
from matplotlib.collections import PatchCollection
from mpl_toolkits.axes_grid1.inset_locator import inset_axes
import numpy as np

# Set high-quality system font
plt.rcParams['font.sans-serif'] = ['Segoe UI', 'Calibri', 'Arial']
plt.rcParams['font.family'] = 'sans-serif'

# Load GeoJSON
with open('test_countries.geojson', 'r', encoding='utf-8') as f:
    geojson = json.load(f)

# Main figure
fig, ax = plt.subplots(figsize=(16, 9.8), dpi=300)
fig.patch.set_facecolor('#F8F9FA')
ax.set_facecolor('#D4E6F1') # Vibrant clean ocean blue

# Extract polygons
default_patches = []
lka_patches = []
mdg_patches = []
ind_patches = []
syc_patches = []
cassia_patches = [] # China, Indonesia, Vietnam for distinction context

def extract_polygons(geom):
    coords_list = []
    if geom['type'] == 'Polygon':
        coords_list.append(geom['coordinates'][0])
    elif geom['type'] == 'MultiPolygon':
        for poly in geom['coordinates']:
            coords_list.append(poly[0])
    return coords_list

for feat in geojson['features']:
    iso = feat['properties'].get('ISO3166-1-Alpha-3', '')
    polys = extract_polygons(feat['geometry'])
    for poly in polys:
        arr = np.array(poly)
        patch = MplPolygon(arr, closed=True)
        if iso == 'LKA':
            lka_patches.append(patch)
        elif iso == 'MDG':
            mdg_patches.append(patch)
        elif iso == 'IND':
            ind_patches.append(patch)
        elif iso == 'SYC':
            syc_patches.append(patch)
        elif iso in ['CHN', 'IDN', 'VNM']:
            cassia_patches.append(patch)
        else:
            default_patches.append(patch)

# Add country collections with clear visible borders and landmasses
pc_default = PatchCollection(default_patches, facecolor='#EAECEE', edgecolor='#95A5A6', linewidth=0.55, zorder=2)
ax.add_collection(pc_default)

# Cassia belt subtle shading for clear distinction
pc_cassia = PatchCollection(cassia_patches, facecolor='#FADBD8', edgecolor='#E59866', linewidth=0.6, linestyle=':', alpha=0.75, zorder=3)
ax.add_collection(pc_cassia)

# True Cinnamon producers
pc_ind = PatchCollection(ind_patches, facecolor='#A9DFBF', edgecolor='#229954', linewidth=0.85, zorder=4)
ax.add_collection(pc_ind)

pc_mdg = PatchCollection(mdg_patches, facecolor='#27AE60', edgecolor='#145A32', linewidth=1.1, zorder=5)
ax.add_collection(pc_mdg)

pc_lka = PatchCollection(lka_patches, facecolor='#0B5345', edgecolor='#F39C12', linewidth=1.8, zorder=6)
ax.add_collection(pc_lka)

pc_syc = PatchCollection(syc_patches, facecolor='#117864', edgecolor='#F39C12', linewidth=1.6, zorder=6)
ax.add_collection(pc_syc)

# Set global coordinate extent
ax.set_xlim(-125, 155)
ax.set_ylim(-48, 72)

# Graticules (Latitude & Longitude grid lines)
for lat in [-40, -23.5, 0, 23.5, 40, 60]:
    style = ':' if abs(lat) == 23.5 else ('--' if lat != 0 else '-')
    col = '#E74C3C' if lat == 0 else ('#D35400' if abs(lat) == 23.5 else '#7F8C8D')
    alpha = 0.7 if lat == 0 else 0.4
    lw = 1.3 if lat == 0 else 0.65
    ax.axhline(lat, color=col, linestyle=style, linewidth=lw, alpha=alpha, zorder=1)
    
for lon in [-120, -60, 0, 60, 120]:
    ax.axvline(lon, color='#7F8C8D', linestyle='--', linewidth=0.5, alpha=0.35, zorder=1)

# Annotate Tropics and Equator
ax.text(-122, 1.3, 'Equator (0°)', color='#C0392B', fontsize=8.5, fontweight='bold', zorder=7)
ax.text(-122, 24.5, 'Tropic of Cancer (23.5° N)', color='#B9770E', fontsize=8, fontstyle='italic', zorder=7)
ax.text(-122, -22.3, 'Tropic of Capricorn (23.5° S)', color='#B9770E', fontsize=8, fontstyle='italic', zorder=7)

# Prominent Callouts & Markers for Ceylon Cinnamon Hubs
# 1. Sri Lanka
ax.scatter([80.7], [7.8], s=280, facecolor='#F1C40F', edgecolor='#78281F', linewidth=2.5, zorder=10)
ax.scatter([80.7], [7.8], s=750, facecolor='none', edgecolor='#F39C12', linewidth=2.0, linestyle='--', zorder=9)
ax.annotate('SRI LANKA (Ceylon)\n[PRIMARY] 85% - 90% Global Supply\n(Primary Indigenous Habitat & World Export Center)', 
            xy=(80.7, 7.8), xytext=(102, 20),
            arrowprops=dict(facecolor='#78281F', edgecolor='#F1C40F', width=2.5, headwidth=9, shrink=0.08),
            fontsize=10.5, fontweight='bold', color='#0B5345',
            bbox=dict(boxstyle='round,pad=0.55', facecolor='#FEF9E7', edgecolor='#F39C12', linewidth=2, alpha=0.97),
            zorder=12)

# 2. Madagascar
ax.scatter([47.0], [-18.7], s=180, facecolor='#27AE60', edgecolor='#145A32', linewidth=2, zorder=10)
ax.annotate('MADAGASCAR\n• 5% - 8% Global Supply\n[Major Secondary Exporter]', 
            xy=(47.0, -18.7), xytext=(6, -35),
            arrowprops=dict(facecolor='#145A32', edgecolor='white', width=1.8, headwidth=7, shrink=0.08),
            fontsize=9.5, fontweight='bold', color='#145A32',
            bbox=dict(boxstyle='round,pad=0.45', facecolor='#EAFAF1', edgecolor='#27AE60', linewidth=1.5, alpha=0.96),
            zorder=12)

# 3. Southern India
ax.scatter([76.5], [9.5], s=140, facecolor='#52BE80', edgecolor='#196F3D', linewidth=1.5, zorder=10)
ax.annotate('SOUTH INDIA (Kerala & Tamil Nadu)\n• ~2% Supply (Western Ghats Rain-Belt)', 
            xy=(76.5, 9.5), xytext=(35, 30),
            arrowprops=dict(facecolor='#196F3D', edgecolor='white', width=1.5, headwidth=6, shrink=0.08),
            fontsize=8.5, fontweight='bold', color='#196F3D',
            bbox=dict(boxstyle='round,pad=0.4', facecolor='#F4F6F6', edgecolor='#52BE80', linewidth=1.3, alpha=0.96),
            zorder=12)

# 4. Seychelles
ax.scatter([55.4], [-4.6], s=130, facecolor='#117864', edgecolor='#F39C12', linewidth=1.5, zorder=10)
ax.annotate('SEYCHELLES\n• <2% Specialty Harvest', 
            xy=(55.4, -4.6), xytext=(65, -15),
            arrowprops=dict(facecolor='#117864', edgecolor='white', width=1.3, headwidth=5, shrink=0.08),
            fontsize=8.5, fontweight='bold', color='#117864',
            bbox=dict(boxstyle='round,pad=0.35', facecolor='#E8F8F5', edgecolor='#117864', linewidth=1.2, alpha=0.96),
            zorder=12)

# Callout for Cassia region distinction
ax.text(108, 48, 'CHINA, INDONESIA & VIETNAM\n[Major Producers of CASSIA (C. cassia),\nNOT True Ceylon Cinnamon]', 
        fontsize=8.2, fontweight='bold', color='#922B21',
        bbox=dict(boxstyle='round,pad=0.45', facecolor='#FDEDEC', edgecolor='#E59866', linewidth=1.2, alpha=0.95),
        zorder=12)

# Title Header Card
title_header = (
    "GLOBAL PRODUCTION & GEOGRAPHIC DISTRIBUTION OF CEYLON CINNAMON\n"
    "Cinnamomum verum (True Cinnamon / دارچینی سیلون) — World Habitat & Commercial Harvest Map"
)
ax.text(0.5, 0.96, title_header, transform=ax.transAxes,
        ha='center', va='top', fontsize=12.5, fontweight='bold', color='#0E6655',
        bbox=dict(boxstyle='round,pad=0.6', facecolor='#FFFFFF', edgecolor='#0E6655', linewidth=2, alpha=0.97),
        zorder=20)

# Legend Card
legend_elements = [
    patches.Patch(facecolor='#0B5345', edgecolor='#F39C12', label='Sri Lanka: Primary Producer (85% - 90% Global Share)'),
    patches.Patch(facecolor='#27AE60', edgecolor='#145A32', label='Madagascar: Secondary Producer (5% - 8% Global Share)'),
    patches.Patch(facecolor='#A9DFBF', edgecolor='#229954', label='South India (Western Ghats): Regional Cultivation (~2%)'),
    patches.Patch(facecolor='#117864', edgecolor='#F39C12', label='Seychelles: Minor Island Cultivation (<2%)'),
    patches.Patch(facecolor='#FADBD8', edgecolor='#E59866', label='Cassia Producers (C. cassia) - High Coumarin / Non-Ceylon'),
    patches.Patch(facecolor='#EAECEE', edgecolor='#95A5A6', label='Non-Cultivating Terrestrial Landmasses (Visible Borders)')
]
leg = ax.legend(handles=legend_elements, loc='lower left', frameon=True, fontsize=9.2,
                title='PRODUCTION CLASSIFICATION & GEOGRAPHIC DOMAINS', title_fontsize=10.2)
leg.get_frame().set_facecolor('#FFFFFF')
leg.get_frame().set_edgecolor('#0E6655')
leg.get_frame().set_linewidth(1.5)
leg.get_frame().set_alpha(0.97)
leg.set_zorder(20)

# Source & Citation Watermark
ax.text(0.98, 0.025, 'Data Sources: FAOSTAT (2024), Sri Lanka Export Development Board (EDB), Unitb.com Botanical Research Monograph Series',
        transform=ax.transAxes, ha='right', va='bottom', fontsize=8.2, color='#4A5568',
        bbox=dict(boxstyle='square,pad=0.35', facecolor='#FFFFFF', edgecolor='#CBD5E0', linewidth=1, alpha=0.92),
        zorder=20)

# Frame styling
ax.set_xticks([])
ax.set_yticks([])
for spine in ax.spines.values():
    spine.set_edgecolor('#0E6655')
    spine.set_linewidth(2.2)

plt.tight_layout()
output_path = r'C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\Cinnamomum verum\261103\ceylon_cinnamon_global_map.png'
plt.savefig(output_path, dpi=300, facecolor=fig.get_facecolor(), bbox_inches='tight')
print('Enhanced Map successfully saved to:', output_path)
