import numpy as np
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import os

OUT_DIR = r"BIYAZ\Khafqan_e_Qalb-2612071755\images"
os.makedirs(OUT_DIR, exist_ok=True)

# 1. Hero Diagram: Classical Unani Nabd (Pulse) & Ayurvedic Nadi Gati in Khafqan
fig, ax = plt.subplots(figsize=(12, 7.0), dpi=300)
ax.set_facecolor('#0f172a')
fig.patch.set_facecolor('#0f172a')

ax.text(0.5, 0.94, "ILM-UN-NABD & NADI PARIKSHA IN KHAFQAN-E-QALB",
        fontsize=15.0, fontweight='bold', color='#f8fafc', ha='center', va='center')
ax.text(0.5, 0.89, "Classical Pulse Patterns from Al-Qanun fi al-Tibb, Zakhira Khwarizm Shahi & Ayurveda",
        fontsize=10.5, color='#38bdf8', ha='center', va='center')

t = np.linspace(0, 4*np.pi, 1000)

waves = [
    ("1. Nabd-e-Sari' wa Qawi (Har / Safrawi-Damawi) — Pitta Manduka Gati (Frog Leap)",
     0.68, '#ef4444', np.abs(np.sin(2.5*t))**0.6 * np.sin(2.5*t)),
    ("2. Nabd-e-Mutawatir wa Da'if / Namli (Barid-Yabis / Sawdawi) — Vata Sarpa Gati (Serpent)",
     0.43, '#8b5cf6', 0.45 * np.sin(4.2*t) + 0.15 * np.sin(7.1*t)),
    ("3. Nabd-e-Mukhtalif wa Ghazaali (Gastric / Ruh Agitation) — Irregular Beats",
     0.18, '#f59e0b', 0.65 * np.sin(1.8*t) * (1 + 0.5*np.sin(0.7*t)))
]

for title, yb, col, sig in waves:
    box = FancyBboxPatch((0.04, yb - 0.07), 0.92, 0.20, boxstyle="round,pad=0.008,rounding_size=0.015",
                         facecolor='#1e293b', edgecolor=col, linewidth=1.8)
    ax.add_patch(box)
    ax.text(0.06, yb + 0.105, title, fontsize=10.0, fontweight='bold', color=col, va='center')
    x_plot = 0.06 + (t / (4*np.pi)) * 0.88
    y_plot = yb + sig * 0.065
    ax.plot(x_plot, y_plot, color=col, linewidth=2.0)

ax.text(0.5, 0.045, "Classical Reference: Ibn Sina (Al-Qanun, Kulliyat) classifies pulse speed (Sur'at), frequency (Tawatur), strength (Quwwat) & irregularity (Ikhtilaf)",
        fontsize=8.8, color='#cbd5e1', ha='center', va='center', style='italic')

ax.set_xlim(0, 1)
ax.set_ylim(0, 1)
ax.axis('off')
plt.tight_layout()
plt.savefig(os.path.join(OUT_DIR, "hero_khafqan_qalb_ecg_overview.jpg"), dpi=300, facecolor=fig.get_facecolor(), bbox_inches='tight')
plt.close()

# 2. Mizaj & Humoral Matrix of Khafqan (Unani Nazria Kafiyat + Qanoon-e-Mufrad Aza)
fig, ax = plt.subplots(figsize=(12, 7.2), dpi=300)
ax.set_facecolor('#0f172a')
fig.patch.set_facecolor('#0f172a')

ax.text(0.5, 0.94, "NAZRIA KAFIYAT (MIZAJ) & KHAFQAN-E-QALB MATRIX",
        fontsize=15.0, fontweight='bold', color='#f8fafc', ha='center', va='center')
ax.text(0.5, 0.89, "Temperament, Pulse Quality (Nabd), Qanoon-e-Mufrad Aza & Therapeutic Direction",
        fontsize=10.5, color='#38bdf8', ha='center', va='center')

cards2 = [
    ("Khafqan-e-Har (Safrawi / Damawi)", "Hot-Dry & Hot-Wet | Ghuddi-Azlati", "#ef4444", (0.04, 0.48), [
        "Cause: Excess heat agitates Ruh-e-Haywani",
        "Nabd (Pulse): Sari' (rapid), Qawi (strong), Azim",
        "Signs: Chest warmth, thirst, anger, red face",
        "Therapy: Mubarridat (Sandal, Tabasheer, Nilofar)"
    ]),
    ("Khafqan-e-Sawdawi (Barid-Yabis)", "Cold-Dry | Azlati-Asabi (Muscular-Nervous)", "#8b5cf6", (0.52, 0.48), [
        "Cause: Melancholic vapors & fear (Tawahhush)",
        "Nabd (Pulse): Sari', Salb (hard/wiry), Da'if",
        "Signs: Dread, insomnia, dry skin, palpitations",
        "Therapy: Mufarrihat (Gaozaban, Badrangboya, Abresham)"
    ]),
    ("Khafqan-e-Balghami (Barid-Ratab)", "Cold-Wet | Asabi-Azlati (Nervous-Muscular)", "#06b6d4", (0.04, 0.08), [
        "Cause: Viscous phlegm obstructs cardiac vessels",
        "Nabd (Pulse): Bati (slow) turning Mutawatir on effort",
        "Signs: Heaviness in chest, lethargy, pallor",
        "Therapy: Munzij-Mushil Balgham, Dawa-ul-Misk, Oud"
    ]),
    ("Khafqan-e-Mi'dawi (Musharakah)", "Gastric / Vagal & Spleen Participation", "#f59e0b", (0.52, 0.08), [
        "Cause: Gastric vapors press Hijab-e-Hajiz (Diaphragm)",
        "Nabd (Pulse): Mukhtalif (irregular) after meals",
        "Signs: Bloating, sour eructation, post-meal racing",
        "Therapy: Jawarish Mastagi, Jawarish Amla, Gulqand"
    ])
]

cw, ch = 0.44, 0.35
for title, sub, col, (x, y), lines in cards2:
    ax.add_patch(FancyBboxPatch((x, y), cw, ch, boxstyle="round,pad=0.01,rounding_size=0.02",
                                facecolor='#1e293b', edgecolor=col, linewidth=2.0))
    ax.add_patch(FancyBboxPatch((x, y + ch - 0.075), cw, 0.075, boxstyle="round,pad=0.01,rounding_size=0.02",
                                facecolor=col, edgecolor='none', alpha=0.18))
    ax.text(x + 0.018, y + ch - 0.026, title, fontsize=10.2, fontweight='bold', color='#ffffff', va='center')
    ax.text(x + 0.018, y + ch - 0.056, sub, fontsize=8.3, color=col, fontweight='bold', va='center')
    ly = y + ch - 0.105
    for ln in lines:
        ax.plot([x + 0.02], [ly], marker='o', markersize=3.5, color=col)
        ax.text(x + 0.035, ly, ln, fontsize=8.3, color='#cbd5e1', va='center')
        ly -= 0.052

ax.set_xlim(0, 1)
ax.set_ylim(0, 1)
ax.axis('off')
plt.tight_layout()
plt.savefig(os.path.join(OUT_DIR, "khafqan_unani_mizaj_causes.jpg"), dpi=300, facecolor=fig.get_facecolor(), bbox_inches='tight')
plt.close()

# 3. Ayurvedic Hridroga & Nadi Pariksha Matrix
fig, ax = plt.subplots(figsize=(12, 7.2), dpi=300)
ax.set_facecolor('#0f172a')
fig.patch.set_facecolor('#0f172a')

ax.text(0.5, 0.94, "AYURVEDIC HRIDROGA & NADI PARIKSHA IN PALPITATIONS",
        fontsize=15.0, fontweight='bold', color='#f8fafc', ha='center', va='center')
ax.text(0.5, 0.89, "Charaka Samhita, Sushruta Samhita & Madhava Nidana Classification",
        fontsize=10.5, color='#38bdf8', ha='center', va='center')

cards3 = [
    ("Vataja Hridroga (Sarpa Gati)", "Dryness, Spandana (Tremor) & Fear", "#8b5cf6", (0.04, 0.48), [
        "Nadi: Fast, thin, zigzag like a serpent (Sarpa)",
        "Symptoms: Dravatva (racing heart), splitting pain",
        "Correlate: Unani Khafqan-e-Sawdawi / Yabis",
        "Formulations: Ashwagandha, Jatamansi, Arjunarishta"
    ]),
    ("Pittaja Hridroga (Manduka Gati)", "Heat, Burning & Rapid Bounding Pulse", "#ef4444", (0.52, 0.48), [
        "Nadi: Fast, jumping like a frog (Manduka)",
        "Symptoms: Sweating, fainting, bitterness, heat",
        "Correlate: Unani Khafqan-e-Har / Safrawi",
        "Formulations: Prabhakar Vati, Brahmi, Chandan"
    ]),
    ("Kaphaja Hridroga (Hamsa Gati)", "Heaviness, Dullness & Congestion", "#06b6d4", (0.04, 0.08), [
        "Nadi: Slow, heavy, gliding like a swan (Hamsa)",
        "Symptoms: Chest heaviness, drowsiness, cough",
        "Correlate: Unani Khafqan-e-Balghami",
        "Formulations: Pushkarmool, Trikatu, Dashamoola"
    ]),
    ("Sannipataja & Krimija Hridroga", "Tridosha Derangement & Severe Debility", "#10b981", (0.52, 0.08), [
        "Nadi: Mixed, erratic, unstable rhythm",
        "Symptoms: Combined heat, tremor & heaviness",
        "Therapy: Hridayarnava Rasa, Saraswatarishta",
        "Principle: Agni correction & Ojas nourishment"
    ])
]

for title, sub, col, (x, y), lines in cards3:
    ax.add_patch(FancyBboxPatch((x, y), cw, ch, boxstyle="round,pad=0.01,rounding_size=0.02",
                                facecolor='#1e293b', edgecolor=col, linewidth=2.0))
    ax.add_patch(FancyBboxPatch((x, y + ch - 0.075), cw, 0.075, boxstyle="round,pad=0.01,rounding_size=0.02",
                                facecolor=col, edgecolor='none', alpha=0.18))
    ax.text(x + 0.018, y + ch - 0.026, title, fontsize=10.2, fontweight='bold', color='#ffffff', va='center')
    ax.text(x + 0.018, y + ch - 0.056, sub, fontsize=8.3, color=col, fontweight='bold', va='center')
    ly = y + ch - 0.105
    for ln in lines:
        ax.plot([x + 0.02], [ly], marker='o', markersize=3.5, color=col)
        ax.text(x + 0.035, ly, ln, fontsize=8.3, color='#cbd5e1', va='center')
        ly -= 0.052

ax.set_xlim(0, 1)
ax.set_ylim(0, 1)
ax.axis('off')
plt.tight_layout()
plt.savefig(os.path.join(OUT_DIR, "tachycardia_types_ecg_comparison.jpg"), dpi=300, facecolor=fig.get_facecolor(), bbox_inches='tight')
plt.close()

# 4. Classical Unani & Ayurvedic Cardiac Tonics
fig, ax = plt.subplots(figsize=(12, 7.2), dpi=300)
ax.set_facecolor('#0f172a')
fig.patch.set_facecolor('#0f172a')

ax.text(0.5, 0.94, "CLASSICAL UNANI & AYURVEDIC CARDIAC PHARMACOPOEIA",
        fontsize=15.0, fontweight='bold', color='#f8fafc', ha='center', va='center')
ax.text(0.5, 0.89, "Mufarrihat & Muqawwiyat-e-Qalb from Kitab al-Adwiyat al-Qalbiya & Qarabadin",
        fontsize=10.5, color='#38bdf8', ha='center', va='center')

cards4 = [
    ("Khamira Abresham Hakim Arshad Wala", "Premier Unani Cardiac Tonic", "#06b6d4", (0.04, 0.48), [
        "Key Ingredients: Abresham, Zafran, Oud, Ambar, Mastagi",
        "Mizaj: Mu'tadil (Balanced) — strengthens Ruh-e-Haywani",
        "Indication: Zauf-e-Qalb & chronic Sawdawi Khafqan",
        "Text: Biyaz-e-Kabiri & Qarabadin-e-Azam"
    ]),
    ("Dawa-ul-Misk & Khamira Gaozaban", "Calming Brain-Heart Axis (Tawahhush)", "#8b5cf6", (0.52, 0.48), [
        "Dawa-ul-Misk Motadil: Balances Har & Barid humors",
        "Khamira Gaozaban Ambari: Relieves fear & palpitations",
        "Badrangboya (Melissa): Verified RCT for benign palpitations",
        "Text: Al-Qanun & Ikseer-e-Azam"
    ]),
    ("Sharbat-e-Sandal, Nilofar & Tabasheer", "Cooling Remedies for Khafqan-e-Har", "#ef4444", (0.04, 0.08), [
        "Action: Mubarrid (cooling) & Musakkin-e-Hararat",
        "Indication: Rapid, forceful Safrawi/Damawi pulse",
        "Ingredients: Sandal Safaid, Gul-e-Nilofar, Araq-e-Gulab",
        "Text: Zakhira Khwarizm Shahi & Tibb-e-Akbari"
    ]),
    ("Arjuna, Prabhakar Vati & Jawarish", "Ayurvedic Hridya & Gastric Khafqan", "#10b981", (0.52, 0.08), [
        "Arjunarishta & Prabhakar Vati: Strengthen heart muscle",
        "Jatamansi & Brahmi: Calm Vata-induced rapid pulse",
        "Jawarish Amla / Mastagi: Resolve gastric-vagal Khafqan",
        "External: Sandal/Gulab Zimad on chest & cold rose water"
    ])
]

for title, sub, col, (x, y), lines in cards4:
    ax.add_patch(FancyBboxPatch((x, y), cw, ch, boxstyle="round,pad=0.01,rounding_size=0.02",
                                facecolor='#1e293b', edgecolor=col, linewidth=2.0))
    ax.add_patch(FancyBboxPatch((x, y + ch - 0.075), cw, 0.075, boxstyle="round,pad=0.01,rounding_size=0.02",
                                facecolor=col, edgecolor='none', alpha=0.18))
    ax.text(x + 0.018, y + ch - 0.026, title, fontsize=10.2, fontweight='bold', color='#ffffff', va='center')
    ax.text(x + 0.018, y + ch - 0.056, sub, fontsize=8.3, color=col, fontweight='bold', va='center')
    ly = y + ch - 0.105
    for ln in lines:
        ax.plot([x + 0.02], [ly], marker='o', markersize=3.5, color=col)
        ax.text(x + 0.035, ly, ln, fontsize=8.3, color='#cbd5e1', va='center')
        ly -= 0.052

ax.set_xlim(0, 1)
ax.set_ylim(0, 1)
ax.axis('off')
plt.tight_layout()
plt.savefig(os.path.join(OUT_DIR, "unani_cardiac_tonics_herbs.jpg"), dpi=300, facecolor=fig.get_facecolor(), bbox_inches='tight')
plt.close()

print("Pure Unani/Ayurvedic/Mizaj/Nabd JPG images generated!")
