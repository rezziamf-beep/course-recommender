"""Builds schools.csv (Mindoro schools first, other schools as a fallback) and a worksheet of Mindoro schools still to verify.
Usage: python build_schools.py CHED_Verified_Schools_Directory_Philippines.docx CHED_Region_IVB_MIMAROPA_HEI_Directory.xlsx"""
import re, csv, sys
import docx

SRC = sys.argv[1] if len(sys.argv) > 1 else "CHED_Verified_Schools_Directory_Philippines.docx"
ROSTER = sys.argv[2] if len(sys.argv) > 2 else "CHED_Region_IVB_MIMAROPA_HEI_Directory.xlsx"
G_IT   = "Information Technology and Computing"
G_ENG  = "Engineering, Architecture and Industrial Technology"
G_BUS  = "Business, Accountancy, Hospitality and Tourism"
G_EDU  = "Education and Teacher Training"
G_HEA  = "Health Sciences"
G_SOC  = "Social Sciences, Communication, Criminology and Arts"
G_NAT  = "Agriculture, Fisheries and Natural Sciences"
COLS = ["school_name", "city", "province", "region", "area", "school_type", "program_group", "program_name",
        "tuition_min", "tuition_max", "tuition_note", "website"]
MIMAROPA = "Region IV-B (MIMAROPA)"

# ---------------- program name -> program group ----------------
ENG_EXACT = {"civil", "mechanical", "electrical", "electronics", "computer", "chemical", "industrial", "mining"}
def group_of(tok):
    t = tok.strip().lower()
    if t in ("law", "theology", "marine transportation", "customs administration"): return None
    if "veterinary" in t or "agribusiness" in t: return G_NAT
    if "engineering" in t or t in ENG_EXACT or "architecture" in t or t == "industrial technology": return G_ENG
    if "information technology" in t or "computer science" in t or "information systems" in t or t == "it": return G_IT
    if any(k in t for k in ("education", "teacher")): return G_EDU
    if any(k in t for k in ("hospitality", "tourism", "cruise ship")): return G_BUS
    if any(k in t for k in ("multimedia", "fine arts", "fashion", "interior design", "film", "animation", "music")): return G_SOC
    if any(k in t for k in ("nursing", "medical", "pharmacy", "therapy", "medicine", "dentistry", "optometry",
                            "public health", "nutrition", "radiologic", "midwifery")): return G_HEA
    if any(k in t for k in ("accountancy", "business", "entrepreneurship", "management")): return G_BUS
    if any(k in t for k in ("agricultur", "forestry", "fisheries", "biology", "chemistry", "physics", "mathematics",
                            "environmental", "food technology", "biochemistry", "sciences")) and "behavioral" not in t and "social" not in t:
        return G_NAT
    if any(k in t for k in ("psychology", "communication", "political", "social work", "criminology", "behavioral",
                            "economics", "international", "foreign service", "diplomacy", "humanities", "arts & letters",
                            "linguistics", "literature", "broadcasting", "library")): return G_SOC
    return "UNMAPPED"

REGIONS = [
 (["baguio"], "Cordillera Administrative Region (CAR)"), (["batac", "ilocos"], "Region I (Ilocos Region)"),
 (["nueva ecija", "angeles", "pampanga", "malolos", "bulacan"], "Region III (Central Luzon)"),
 (["laguna", "cavite", "batangas", "lipa"], "Region IV-A (CALABARZON)"),
 (["calapan", "mindoro"], MIMAROPA), (["legazpi", "albay", "naga", "camarines"], "Region V (Bicol Region)"),
 (["iloilo"], "Region VI (Western Visayas)"),
 (["bacolod", "negros", "talisay", "kabankalan", "dumaguete"], "Negros Island Region (NIR)"),
 (["cebu"], "Region VII (Central Visayas)"), (["leyte", "tacloban", "baybay"], "Region VIII (Eastern Visayas)"),
 (["davao"], "Region XI (Davao Region)"), (["cagayan de oro", "iligan", "bukidnon", "maramag"], "Region X (Northern Mindanao)"),
 (["zamboanga"], "Region IX (Zamboanga Peninsula)"), (["butuan"], "Region XIII (Caraga)"),
]
def region_of(city, ti):
    if ti == 0: return "National Capital Region (NCR)"
    c = city.lower()
    for keys, label in REGIONS:
        if any(k in c for k in keys): return label
    return "UNKNOWN"

def tuition(text):
    nums = [int(n.replace(",", "")) for n in re.findall(r"₱\s*([\d,]+)", text)]
    if text.strip().lower().startswith("free"):
        return 0, (nums[1] if len(nums) >= 2 else (nums[0] if nums else 0))
    if not nums: return "", ""
    return nums[0], (nums[1] if len(nums) >= 2 else nums[0])

def stype(t):
    return "SUC" if "(SUC)" in t else "LUC" if "(LUC)" in t else "Private"

# ---------------- Mindoro schools (programs taken from the sources noted) ----------------
FREE = "Free for eligible students (RA 10931); other fees may apply"
def m(name, city, prov, typ, group, progs, lo, hi, note, web):
    return [name, city, prov, MIMAROPA, "Mindoro", typ, group, progs, lo, hi, note, web]
MINSU = ("Mindoro State University (MinSU)", "Victoria (main), Calapan City, Bongabong", "Oriental Mindoro", "SUC")
OMSC = ("Occidental Mindoro State University (OMSU, formerly OMSC)", "San Jose, Sablayan, Mamburao", "Occidental Mindoro", "SUC")
DWCC = ("Divine Word College of Calapan (DWCC)", "Calapan City", "Oriental Mindoro", "Private")
mindoro = [
 # MinSU: program names from MinSU's own documents (campus assignment must still be confirmed)
 m(*MINSU, G_NAT, "BS Agriculture, BS Agroforestry, BS Horticulture, BS Fisheries, BS Environmental Science", 0, 0, FREE, "https://www.minsu.edu.ph"),
 m(*MINSU, G_ENG, "BS Agricultural and Biosystems Engineering, BS Computer Engineering", 0, 0, FREE, "https://www.minsu.edu.ph"),
 m(*MINSU, G_IT, "BS Information Technology", 0, 0, FREE, "https://www.minsu.edu.ph"),
 m(*MINSU, G_EDU, "Bachelor of Secondary Education, Bachelor of Elementary Education, Bachelor of Technical-Vocational Teacher Education, Bachelor of Technology and Livelihood Education", 0, 0, FREE, "https://www.minsu.edu.ph"),
 m(*MINSU, G_BUS, "BS Tourism Management, BS Hospitality Management, BS Entrepreneurship", 0, 0, FREE, "https://www.minsu.edu.ph"),
 m(*MINSU, G_SOC, "BA English Language, BA Political Science, BA Psychology, BS Criminology", 0, 0, FREE, "https://www.minsu.edu.ph"),
 # OMSC: only programs found in OMSC/PRC sources so far
 m(*OMSC, G_IT, "BS Information Technology", 0, 0, FREE, "https://www.omsc.edu.ph"),
 m(*OMSC, G_SOC, "BS Criminology", 0, 0, FREE, "https://www.omsc.edu.ph"),
 m(*OMSC, G_EDU, "Bachelor of Secondary Education, Bachelor of Elementary Education", 0, 0, FREE, "https://www.omsc.edu.ph"),
]
dw_note = None  # DWCC rows are added from the directory file below

d = docx.Document(SRC)
rows, unmapped, skipped = [], set(), set()
for ti, tbl in enumerate(d.tables):
    for r in tbl.rows[1:]:
        name, city, typ, tui, progs, web = [c.text.strip() for c in r.cells]
        region = region_of(city, ti)
        lo, hi = tuition(tui)
        site = "https://" + web if web and not web.startswith("http") else web
        by_group = {}
        for tok in [p.strip() for p in progs.split(",") if p.strip()]:
            g = group_of(tok)
            if g is None: skipped.add(tok)
            elif g == "UNMAPPED": unmapped.add(tok)
            else: by_group.setdefault(g, []).append(tok)
        for g, toks in by_group.items():
            if "Divine Word College of Calapan" in name:
                mindoro.append(m(*DWCC, g, ", ".join(toks), lo, hi, tui, site))
            else:
                rows.append([name, city, "", region, "Outside Mindoro", stype(typ), g, ", ".join(toks), lo, hi, tui, site])

with open("schools.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f); w.writerow(COLS); w.writerows(mindoro + rows)

# ---------------- worksheet: every other Mindoro entry in the CHED roster, programs left blank ----------------
import pandas as pd
ro = pd.read_excel(ROSTER, sheet_name="HEI Directory")
ro.columns = ["name", "province", "city", "type", "site", "programs", "tuition", "tstatus", "ched", "src", "note"]
ro = ro[ro["province"].isin(["Oriental Mindoro", "Occidental Mindoro"])]
COVERED = ("Mindoro State University", "Occidental Mindoro State University", "Divine Word College of Calapan")
todo = ro[~ro["name"].str.startswith(COVERED)]
def rtype(t): return "SUC" if "SUC" in t else ("Local college" if "Local" in t else "Private")
with open("mindoro_schools_to_verify.csv", "w", newline="", encoding="utf-8") as f:
    w = csv.writer(f)
    w.writerow(["school_name", "city", "province", "school_type", "website", "roster_tuition_status",
                "program_group", "program_name", "tuition_min", "tuition_max", "tuition_note", "verified_by_and_date"])
    for _, r in todo.iterrows():
        free = r["tuition"].startswith("₱0")
        w.writerow([r["name"], r["city"], r["province"], rtype(r["type"]), "" if pd.isna(r["site"]) else r["site"], r["tuition"],
                    "", "", 0 if free else "", 0 if free else "", "Free for eligible students (RA 10931); other fees may apply" if free else "", ""])
print("Roster entries in Mindoro:", len(ro), "| to verify (no programs yet):", len(todo))
import collections
print("Mindoro rows:", len(mindoro), "| outside rows:", len(rows))
print("Unmapped:", sorted(unmapped), "| Skipped:", sorted(skipped))
print("Mindoro rows per group:", dict(collections.Counter(r[6] for r in mindoro)))
print("Outside rows per group:", dict(collections.Counter(r[6] for r in rows)))
