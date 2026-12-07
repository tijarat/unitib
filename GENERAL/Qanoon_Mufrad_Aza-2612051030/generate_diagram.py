# -*- coding: utf-8 -*-
import os
import matplotlib.pyplot as plt
import matplotlib.patches as patches

OUT_PATH = r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\GENERAL\Qanoon_Mufrad_Aza-2612051030\images\qanoon_mufrad_aza_6_tahreekat_diagram.png"
os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)

plt.rcParams['font.sans-serif'] = ['Segoe UI', 'Calibri', 'Arial']
plt.rcParams['font.family'] = 'sans-serif'

fig, ax = plt.subplots(figsize=(12, 7.5), dpi=300)
fig.patch.set_facecolor('#F8FAF9')
ax.set_facecolor('#F8FAF9')
ax.set_xlim(0, 12)
ax.set_ylim(0, 7.5)
ax.axis('off')

# Title Banner
title_rect = patches.FancyBboxPatch((0.4, 6.45), 11.2, 0.85, boxstyle="round,pad=0.1", facecolor='#1B5E20', edgecolor='#0E4B25', linewidth=1.5)
ax.add_patch(title_rect)
ax.text(6.0, 6.98, "Qanoon-e-Mufrad Aza (Simple Organopathic Law) — The 3 Systems & 6 Tahreekat Cycle", fontsize=13.5, fontweight='bold', color='#FFFFFF', ha='center', va='center')
ax.text(6.0, 6.65, "Three Primary Organ Systems (Nervous, Muscular, Glandular) & Six Functional States", fontsize=10, color='#C8E6C9', ha='center', va='center')

# 3 Core System Cards (Top Row)
systems = [
    (0.5, 4.35, 3.4, 1.75, '#E3F2FD', '#1565C0', "1. NERVOUS SYSTEM (Asabi)", "Center: Brain & Nerves", "Quality: Cold & Moist (Tar / Ratoobat)", "Temperament: Phlegmatic / Balghami"),
    (4.3, 4.35, 3.4, 1.75, '#FFF3E0', '#E65100', "2. MUSCULAR SYSTEM (Uzlati)", "Center: Heart & Muscles", "Quality: Dry & Cold/Hot (Khushk / Riyah)", "Temperament: Melancholic / Saudawi"),
    (8.1, 4.35, 3.4, 1.75, '#FCE4EC', '#AD1457', "3. GLANDULAR SYSTEM (Ghoodi)", "Center: Liver & Glands", "Quality: Hot & Moist/Dry (Garm / Hararat)", "Temperament: Bilious-Sanguine / Safrawi-Damvi")
]

for x, y, w, h, fc, ec, t1, t2, t3, t4 in systems:
    box = patches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.08", facecolor=fc, edgecolor=ec, linewidth=1.8)
    ax.add_patch(box)
    ax.text(x + w/2, y + 1.42, t1, fontsize=10.5, fontweight='bold', color=ec, ha='center', va='center')
    ax.text(x + w/2, y + 1.02, t2, fontsize=9.2, fontweight='bold', color='#212121', ha='center', va='center')
    ax.text(x + w/2, y + 0.65, t3, fontsize=8.8, color='#37474F', ha='center', va='center')
    ax.text(x + w/2, y + 0.30, t4, fontsize=8.5, style='italic', color='#546E7A', ha='center', va='center')

# Arrows between systems
ax.annotate("", xy=(4.25, 5.25), xytext=(3.95, 5.25), arrowprops=dict(arrowstyle="->", color='#1B5E20', lw=2.2))
ax.annotate("", xy=(8.05, 5.25), xytext=(7.75, 5.25), arrowprops=dict(arrowstyle="->", color='#1B5E20', lw=2.2))

# 6 Tahreekat Section Header
sub_rect = patches.FancyBboxPatch((0.5, 3.55), 11.0, 0.48, boxstyle="round,pad=0.05", facecolor='#2E7D32', edgecolor='#1B5E20', linewidth=1.0)
ax.add_patch(sub_rect)
ax.text(6.0, 3.79, "Six Functional States (Shash Tahreekat) — Progressive Temperamental Shift", fontsize=11, fontweight='bold', color='#FFFFFF', ha='center', va='center')

# 6 Tahreekat Grid (2 rows x 3 cols)
states = [
    (0.5, 2.05, 3.4, 1.2, '#E8F5E9', '#2E7D32', "1. Asabi-Uzlati (Moist-Cold)", "Primary: Nervous | Support: Muscular"),
    (4.3, 2.05, 3.4, 1.2, '#FFFDE7', '#F9A825', "3. Uzlati-Asabi (Dry-Cold)", "Primary: Muscular | Support: Nervous"),
    (8.1, 2.05, 3.4, 1.2, '#FFEBEE', '#C62828', "5. Ghoodi-Uzlati (Hot-Dry)", "Primary: Glandular | Support: Muscular"),
    (0.5, 0.55, 3.4, 1.2, '#E1F5FE', '#0277BD', "2. Asabi-Ghoodi (Moist-Hot)", "Primary: Nervous | Support: Glandular"),
    (4.3, 0.55, 3.4, 1.2, '#FFF3E0', '#EF6C00', "4. Uzlati-Ghoodi (Dry-Hot)", "Primary: Muscular | Support: Glandular"),
    (8.1, 0.55, 3.4, 1.2, '#F3E5F5', '#6A1B9A', "6. Ghoodi-Asabi (Hot-Moist)", "Primary: Glandular | Support: Nervous"),
]

for x, y, w, h, fc, ec, title, desc in states:
    card = patches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.06", facecolor=fc, edgecolor=ec, linewidth=1.4)
    ax.add_patch(card)
    ax.text(x + w/2, y + 0.78, title, fontsize=10, fontweight='bold', color=ec, ha='center', va='center')
    ax.text(x + w/2, y + 0.35, desc, fontsize=8.8, color='#263238', ha='center', va='center')

# Footer note
ax.text(6.0, 0.15, "UniTib.com — Educational Schematic for Qanoon-e-Mufrad Aza (Simple Organopathic Law)", fontsize=8.5, color='#607D8B', ha='center', va='center')

plt.tight_layout()
plt.savefig(OUT_PATH, dpi=300, facecolor=fig.get_facecolor(), bbox_inches='tight')
plt.close()
print("Diagram generated:", OUT_PATH)
