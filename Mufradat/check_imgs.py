import os, glob, re

for p in glob.glob(r"C:\Users\muhiuddin\OneDrive - Punjab Group of Colleges\Projects\UNITIB\Mufradat\*\*\*.html"):
    if "monograph" in p.lower():
        with open(p, "r", encoding="utf-8") as f:
            c = f.read()
            m = re.findall(r'src=["\']([^"\']+)["\']', c)
            print(os.path.basename(p), "Total imgs:", len(m))
            for s in m[:4]:
                print("   ", s)
