"""
Single source of truth for the R&D assessment.
Run:  python3 tools/schema.py  -> writes config/schema.json and config/institution.json
Everything else (website, Word/PDF forms, Excel workbook, upload reader) reads these files,
so a field or metric changed here changes everywhere.

Field codes (e.g. B01) are permanent identifiers: they appear on the printed forms,
as PDF form-field names, as Excel column headers and as keys in the database.
Yearly fields are stored as  CODE_YYYY  (e.g. B01_2025).
"""
import json, os, sys

YEARS = [2024, 2025, 2026]

SECTIONS = [
  # (id, title, kind, note)
  ("A", "Faculty and research-capacity snapshot", "num", "As on the date of entry / visit."),
  ("B", "Research projects", "year", "Number of projects, by calendar year."),
  ("C", "Grants and research funding", "year", "Amounts in ₹ lakh (1 lakh = 100,000) received in that year."),
  ("D", "Publications and quality", "year", "Count each paper once, in its year of publication."),
  ("E", "Bibliometric impact", "num", "From Scopus / SciVal / Web of Science on the date of entry. Leave blank if not available."),
  ("F", "Collaboration", "year", "Papers or projects with partners outside the department."),
  ("G", "IPR, innovation and translation", "year", ""),
  ("H", "PhD, training, dissemination and recognition", "year", ""),
  ("I", "Clinical research, student research and societal impact", "year", ""),
  ("J", "Research governance and integrity checklist", "chk", "Y = in place with evidence · P = partly · N = not in place · NA = not applicable"),
  ("K", "Qualitative rating", "rate", "1 Inadequate · 2 Emerging · 3 Adequate · 4 Good · 5 Exemplary"),
  ("L", "SWOT, thrust areas and plan", "text", "One point per line."),
  ("M", "Institutional support needed", "tick", "Tick (✓) every support the department needs."),
  ("N", "Evidence verification (visiting team only)", "verify", "Y = verified against documents · P = partly · N = not verified"),
]

F = []  # fields
def add(sec, code, key, label, unit="", forms=("HOD", "TEAM"), help=""):
    F.append(dict(sec=sec, code=code, key=key, label=label, unit=unit, forms=list(forms), help=help))

# A — snapshot
for c, k, l in [
  ("A01","fac","Teaching faculty in position (incl. Senior Residents)"),
  ("A02","facIndexed","Faculty with ≥1 Scopus/WoS-indexed paper (2024–26)"),
  ("A03","facAreas","Faculty who have identified priority research areas"),
  ("A04","facProfiles","Faculty with updated ORCID / Scopus / IRINS profiles"),
  ("A05","earlyCareer","Early-career faculty (Assistant Prof. / Senior Resident)"),
  ("A06","earlyActive","…of whom have ≥1 indexed paper or project (2024–26)"),
  ("A07","phdGuides","Recognised PhD guides"),
  ("A08","guidesWithScholars","Guides with registered PhD scholars"),
  ("A09","phdScholars","PhD scholars currently registered"),
  ("A10","pgStudents","PG students enrolled (MD/MS/DM/MCh/MSc)"),
  ("A11","protectedHrs","Average protected research time (hours / faculty / week)"),
  ("A12","labs","Dedicated research labs / research space (number)"),
  ("A13","equipment","Major research equipment ≥ ₹5 lakh available (number)"),
]: add("A", c, k, l)
# B — projects
for c, k, l in [
  ("B01","projIntOng","Intramural / seed projects — ongoing"),
  ("B02","projIntComp","Intramural / seed projects — completed"),
  ("B03","projExtOng","Extramural projects — ongoing (ICMR, DST, DBT, ANRF etc.)"),
  ("B04","projExtComp","Extramural projects — completed"),
  ("B05","projIntl","International collaborative projects"),
  ("B06","projIndustry","Industry-sponsored projects (excluding drug trials)"),
  ("B07","projSub","Projects submitted, decision awaited"),
]: add("B", c, k, l)
# C — funding
for c, k, l, u in [
  ("C01","grantInt","Intramural / seed grant received","₹ lakh"),
  ("C02","grantExt","Extramural grant received — national agencies","₹ lakh"),
  ("C03","grantIntl","International grant received","₹ lakh"),
  ("C04","grantIndustry","Industry / CSR research funding received","₹ lakh"),
  ("C05","grantApplied","Grant applications submitted","number"),
  ("C06","grantAwarded","Grant applications awarded","number"),
]: add("C", c, k, l, u)
# D — publications
for c, k, l in [
  ("D01","pubIndexed","Papers in Scopus / WoS-indexed journals"),
  ("D02","pubQ1","…of which in Q1 journals (SJR / JCR)"),
  ("D03","pubQ2","…of which in Q2 journals"),
  ("D04","pubYdu","…of which carry the correct Yenepoya affiliation"),
  ("D05","pubLead","…of which a department member is first or corresponding author"),
  ("D06","pubOA","…of which are open access"),
  ("D07","pubOther","Other peer-reviewed papers (non-indexed)"),
  ("D08","book","Books authored / edited"),
  ("D09","chapter","Book chapters"),
  ("D10","pubRetract","Retractions / expressions of concern (integrity flag)"),
]: add("D", c, k, l)
# E — bibliometrics (snapshot)
for c, k, l in [
  ("E01","citations","Total citations to the department's 2024–26 papers"),
  ("E02","hDept","Department h-index (combined, Scopus)"),
  ("E03","hMedian","Median faculty h-index (Scopus)"),
  ("E04","fwci","Field-Weighted Citation Impact, 2024–26 (SciVal)"),
  ("E05","top10","Papers in the top 10% most-cited worldwide (SciVal)"),
]: add("E", c, k, l)
# F — collaboration
for c, k, l in [
  ("F01","pubIntl","Indexed papers with international co-authors"),
  ("F02","pubIndustry","Indexed papers with industry co-authors"),
  ("F03","pubInterdept","Indexed papers with other YDU departments / colleges"),
  ("F04","mou","Active MoUs / formal collaborations (new in year)"),
]: add("F", c, k, l)
# G — IPR & translation
for c, k, l in [
  ("G01","patFiled","Patents filed / published"),
  ("G02","patGranted","Patents granted"),
  ("G03","patLicensed","Patents / technologies licensed or commercialised"),
  ("G04","copyright","Copyrights / software / design registrations"),
  ("G05","innov","Prototypes / devices / start-ups incubated"),
  ("G06","guideline","Contributions to clinical guidelines / policy documents"),
  ("G07","products","Tools, apps or protocols adopted in clinical practice"),
]: add("G", c, k, l)
# H — PhD, training, dissemination
for c, k, l in [
  ("H01","phdEnrolled","New PhD scholars enrolled"),
  ("H02","phdAwarded","PhDs awarded under department guides"),
  ("H03","presFac","Conference presentations — faculty (national)"),
  ("H04","presIntl","Conference presentations — faculty (international)"),
  ("H05","presStu","Conference presentations — PG / UG students"),
  ("H06","confCond","Conferences / CMEs conducted by the department"),
  ("H07","workshop","Research-methodology workshops / trainings conducted"),
  ("H08","trainAttend","Research trainings attended by faculty"),
  ("H09","invited","Invited talks / resource-person roles"),
  ("H10","awards","Awards and recognitions (faculty and students)"),
  ("H11","editorial","Editorial-board / peer-reviewer roles"),
  ("H12","fellowship","Research fellowships received (national / international)"),
]: add("H", c, k, l)
# I — clinical research, students, society
for c, k, l, u in [
  ("I01","ctri","Clinical trials (CTRI-registered)",""),
  ("I02","consult","Consultancy projects",""),
  ("I03","consultAmt","Consultancy revenue","₹ lakh"),
  ("I04","sts","ICMR-STS / UG student research projects",""),
  ("I05","pgPub","PG dissertations published as papers",""),
  ("I06","ugPub","Papers with UG student authors",""),
  ("I07","outreach","Research-based community / outreach programmes",""),
  ("I08","sdgProj","Projects explicitly mapped to UN SDGs",""),
  ("I09","dataset","Datasets / registries / biobanks created or maintained",""),
  ("I10","media","Public engagement / media coverage of research",""),
]: add("I", c, k, l, u)
# J — checklist
for i, l in enumerate([
  "Long-term and short-term research goals documented",
  "Department research thrust areas defined",
  "Departmental research coordinator / committee in place",
  "Master list of projects (completed, ongoing, submitted) maintained",
  "Register of publications, patents and copyrights maintained",
  "Log of conference presentations (faculty, PG, UG) maintained",
  "Collaborations mapped, with their outcomes",
  "Research training needs of faculty assessed",
  "Department research page on the website updated",
  "Evidence files for 2024–26 available (sanction letters, DOIs, certificates)",
  "Faculty aware of YDU research incentive and APC provisions",
  "Ethics approvals tracked for all projects",
  "Plagiarism check (e.g., URKUND/Turnitin) used before submission",
  "Research data stored and backed up as per a data-management plan",
  "Mentoring of early-career faculty for research in place",
  "Research targets / benchmarks set for 2026–27",
], 1): add("J", f"J{i:02d}", f"chk{i}", l)
# K — ratings
for i, l in enumerate([
  "Quality of research output and publication standards",
  "Funding capacity and grant-seeking",
  "Infrastructure, equipment and data resources",
  "Collaboration and interdisciplinary engagement",
  "Student (UG/PG) research culture",
  "Documentation and evidence readiness",
  "Innovation, IPR and translational potential",
  "Societal and clinical impact of research",
], 1): add("K", f"K{i:02d}", f"rate{i}", l)
# L — text
for c, k, l, forms in [
  ("L01","strengths","Strengths",("HOD","TEAM")),
  ("L02","weaknesses","Weaknesses",("HOD","TEAM")),
  ("L03","opportunities","Opportunities",("HOD","TEAM")),
  ("L04","threats","Threats / constraints",("HOD","TEAM")),
  ("L05","thrust","Proposed thrust areas (1–3)",("HOD","TEAM")),
  ("L06","sdgs","UN SDGs addressed (numbers, e.g. 3, 4, 10)",("HOD","TEAM")),
  ("L07","rec","Recommendations and action points, with timeline",("HOD","TEAM")),
  ("L08","supNotes","Specific support requests / remarks",("HOD","TEAM")),
]: add("L", c, k, l, forms=forms)
# M — support
SUPPORT = [
  ("M01","Seed / intramural grant","YRC / YDU R&D office"),
  ("M02","APC (article processing charge) support","YDU R&D office"),
  ("M03","Publication and research incentives — awareness / claims","YDU R&D office"),
  ("M04","Biostatistics and data-analysis support","Statistics unit"),
  ("M05","Ethics submission guidance","Research Ethics Forum / YEC"),
  ("M06","Grant-writing workshop (ICMR / DST / DBT / ANRF)","YRC"),
  ("M07","Research methodology training","YRC / PG-PhD Research Vertical"),
  ("M08","Patent, copyright and IPR filing","Innovation & IPR Forum / Technology Incubator"),
  ("M09","Laboratory, equipment or core-facility access","YRC"),
  ("M10","Interdisciplinary collaboration match-making","Interdisciplinary Faculty Research Forum"),
  ("M11","PhD guide recognition and scholar intake","PG/PhD Research Vertical"),
  ("M12","Clinical-trial set-up and CTRI registration","Clinical Trial Forum"),
  ("M13","Student research (ICMR-STS, UG projects)","Student Research Forum / Genesis club"),
  ("M14","Library, databases and bibliometric tools (Scopus/SciVal)","Central Library"),
  ("M15","Manuscript writing and language editing","YRC"),
  ("M16","Protected research time / workload policy","Office of the Principal/Dean"),
  ("M17","International collaboration and funding links","YDU International Relations"),
]
for c, l, ch in SUPPORT: add("M", c, "sup_" + c, l, help=ch)
# N — verification (team only)
for i, s in enumerate("ABCDEFGHI", 1):
    t = [x for x in SECTIONS if x[0] == s][0][1]
    add("N", f"N{i:02d}", f"ver{s}", f"Section {s}: {t}", forms=("TEAM",))
add("N", "N10", "verRemarks", "Panel remarks on evidence", forms=("TEAM",))

KIND = {s[0]: s[2] for s in SECTIONS}
for f in F:
    f["kind"] = KIND[f["sec"]]
    if f["code"] == "N10": f["kind"] = "text"

# ---------------- metrics & domains ----------------
# term lists: [code, weight]; yearly codes are summed over YEARS.
DOMAINS = [
 dict(k="pub",   l="Publication volume & quality", w=15),
 dict(k="impact",l="Research impact (bibliometrics)", w=10),
 dict(k="fund",  l="Grants & funding", w=15),
 dict(k="proj",  l="Projects & clinical research", w=10),
 dict(k="ipr",   l="IPR, innovation & translation", w=10),
 dict(k="collab",l="Collaboration", w=10),
 dict(k="phd",   l="PhD & research capacity", w=10),
 dict(k="diss",  l="Dissemination, recognition & student research", w=5),
 dict(k="soc",   l="Societal impact", w=5),
 dict(k="eng",   l="Faculty research engagement", w=5),
 dict(k="gov",   l="Governance & integrity", w=5),
 dict(k="rate",  l="Qualitative rating (panel)", w=0),
]
M = []
def met(id, d, l, typ, target, unit, num=None, den=None, code=None, fmt="0.00"):
    M.append(dict(id=id, domain=d, l=l, type=typ, target=target, unit=unit, num=num or [], den=den or [], code=code, fmt=fmt))
# perFac: Σ(num)/faculty  · ratio: Σ(num)/Σ(den)×100 · direct: value of code · chk / rate: section averages
met("M01","pub","Indexed papers per faculty (3 yrs)","perFac",3,"papers / faculty",[["D01",1]])
met("M02","pub","Weighted publication output per faculty","perFac",5,"points / faculty",[["D01",1],["D02",1],["D03",0.5],["D07",0.25],["D08",2],["D09",0.5]])
met("M03","pub","Correct Yenepoya affiliation","ratio",100,"% of indexed",[["D04",1]],[["D01",1]],fmt="0.0")
met("M04","pub","Lead (first / corresponding) authorship","ratio",60,"% of indexed",[["D05",1]],[["D01",1]],fmt="0.0")
met("M05","impact","Q1 share of indexed papers","ratio",30,"% of indexed",[["D02",1]],[["D01",1]],fmt="0.0")
met("M06","impact","Citations per indexed paper","ratio",5,"citations / paper",[["E01",0.01]],[["D01",1]],fmt="0.0")
met("M07","impact","Median faculty h-index","direct",10,"h-index",code="E03",fmt="0.0")
met("M08","impact","Field-Weighted Citation Impact","direct",1.0,"FWCI (world = 1)",code="E04")
met("M09","impact","Open-access share","ratio",60,"% of indexed",[["D06",1]],[["D01",1]],fmt="0.0")
met("M10","fund","Research income per faculty (3 yrs)","perFac",3,"₹ lakh / faculty",[["C01",1],["C02",1],["C03",1],["C04",1],["I03",1]])
met("M11","fund","External funding per faculty (3 yrs)","perFac",2,"₹ lakh / faculty",[["C02",1],["C03",1],["C04",1]])
met("M12","fund","Grant success rate","ratio",30,"% of applications",[["C06",1]],[["C05",1]],fmt="0.0")
met("M13","fund","Grant applications per faculty (3 yrs)","perFac",1,"applications / faculty",[["C05",1]])
met("M14","proj","Project points per faculty","perFac",2,"points / faculty",[["B01",1],["B02",1],["B03",2],["B04",2],["B05",2],["B06",2],["B07",0.5]])
met("M15","proj","Clinical trials and consultancy per faculty","perFac",0.3,"points / faculty",[["I01",2],["I02",1]])
met("M16","ipr","IPR points per faculty","perFac",0.3,"points / faculty",[["G01",2],["G02",4],["G03",6],["G04",1]])
met("M17","ipr","Translation points per faculty","perFac",0.2,"points / faculty",[["G05",2],["G06",2],["G07",2]])
met("M18","collab","International co-authorship","ratio",15,"% of indexed",[["F01",1]],[["D01",1]],fmt="0.0")
met("M19","collab","Inter-departmental co-authorship","ratio",30,"% of indexed",[["F03",1]],[["D01",1]],fmt="0.0")
met("M20","collab","Industry & international engagement per faculty","perFac",0.3,"points / faculty",[["F02",1],["F04",1],["B05",2],["B06",2]])
met("M21","phd","PhD capacity per faculty","perFac",1,"points / faculty",[["A07",2],["A09",1],["H01",1],["H02",2]])
met("M22","phd","Guide utilisation","ratio",100,"% of guides with scholars",[["A08",1]],[["A07",1]],fmt="0.0")
met("M23","diss","Dissemination & recognition per faculty","perFac",3,"points / faculty",[["H03",0.5],["H04",1],["H06",2],["H07",1],["H09",0.5],["H10",1],["H11",0.5],["H12",2]])
met("M24","diss","Student research per faculty","perFac",1,"points / faculty",[["H05",0.5],["I04",1],["I05",1],["I06",1]])
met("M25","soc","Societal impact per faculty","perFac",0.5,"points / faculty",[["I07",1],["I08",1],["I09",2],["I10",0.5]])
met("M26","eng","Faculty with ≥1 indexed paper","ratio",80,"% of faculty",[["A02",1]],[["A01",1]],fmt="0.0")
met("M27","eng","Faculty with identified research areas","ratio",100,"% of faculty",[["A03",1]],[["A01",1]],fmt="0.0")
met("M28","eng","Early-career research engagement","ratio",70,"% of early-career",[["A06",1]],[["A05",1]],fmt="0.0")
met("M29","eng","Faculty with updated research profiles","ratio",100,"% of faculty",[["A04",1]],[["A01",1]],fmt="0.0")
met("M30","gov","Governance & integrity checklist","chk",100,"% (Y=1, P=0.5)",fmt="0.0")
met("M31","rate","Panel rating (mean of K01–K08)","rate",100,"% of maximum",fmt="0.0")
# ratio M06 uses weight 0.01 then ×100 → citations/paper; keep note for readers
for m in M:
    if m["id"] == "M06": m["note"] = "Σcitations ÷ Σindexed papers"

BANDS = [[75,"A+","Excellent"],[60,"A","Strong"],[45,"B","Developing"],[30,"C","Emerging"],[0,"D","Needs focused support"]]

# ---------------- departments ----------------
GROUPS = ["Pre-clinical","Para-clinical","Clinical — medical & allied","Clinical — surgical & allied",
          "Super-speciality — medical","Super-speciality — surgical","Audiology & Speech-Language Pathology","Support departments"]
DEPTS = [
 # code, name, group, [(sheet, unit-label or None)]
 ("ANAT","Anatomy",0,[("Anatomy",None)]),
 ("PHYS","Physiology",0,[("Physiology",None)]),
 ("BIOC","Biochemistry",0,[("Biochemistry",None)]),
 ("PATH","Pathology",1,[("Pathology",None)]),
 ("MICR","Microbiology",1,[("Microbiology",None)]),
 ("PHAR","Pharmacology",1,[("Pharmacology",None)]),
 ("FMT","Forensic Medicine & Toxicology",1,[("Forensic Medicine& Toxicology",None)]),
 ("CMED","Community Medicine",1,[("Com. Medicine",None)]),
 ("GMED","General Medicine",2,[("General Medicine",None)]),
 ("PAED","Paediatrics",2,[("Paediatrics",None)]),
 ("PSYC","Psychiatry",2,[("Psychiatry",None)]),
 ("DVL","Dermatology, Venereology & Leprosy",2,[("Dermatology",None)]),
 ("RESP","Respiratory Medicine",2,[("Respiratory Medicine",None)]),
 ("EMED","Emergency Medicine",2,[("Emergency Medicine",None)]),
 ("GERI","Geriatric Medicine",2,[("Geriatric Medicine",None)]),
 ("RADD","Radio-Diagnosis",2,[("RadioDiagnosis",None)]),
 ("RONC","Radiation Oncology",2,[("Radiation Oncology",None)]),
 ("ANAE","Anaesthesiology",2,[("Anaesthesiology",None)]),
 ("PMR","Physical Medicine & Rehabilitation",2,[]),
 ("GSUR","General Surgery",3,[("General Surgery",None)]),
 ("ORTH","Orthopaedics",3,[("Orthopaedics",None)]),
 ("ENT","ENT (Otorhinolaryngology)",3,[("ENT Otorhinolaryngology",None)]),
 ("OPHT","Ophthalmology",3,[("Ophthalmology",None)]),
 ("OBG","Obstetrics & Gynaecology",3,[("OBG",None)]),
 ("DENT","Dentistry",3,[]),
 ("CARD","Cardiology",4,[("Super splty","DM - Cardiology")]),
 ("NEUR","Neurology",4,[("Neurology",None),("Super splty","DM - Neurology")]),
 ("NEPH","Nephrology",4,[("Nephrology",None)]),
 ("MONC","Medical Oncology",4,[("Super splty","DM - Medical Oncology"),("Super splty","DM - Oncology")]),
 ("CCM","Critical Care Medicine",4,[("Super splty","DM - Critical Care Medicine")]),
 ("ENDO","Endocrinology",4,[]),
 ("MGAS","Medical Gastroenterology",4,[]),
 ("NUCM","Nuclear Medicine",4,[("Super splty","Nuclear Medicine")]),
 ("OPAT","Onco-Pathology",4,[("Oncopathology",None)]),
 ("IHBT","Immunohaematology & Blood Transfusion",4,[("Super splty","Immunohematology & Blood transfusion (IHBT)")]),
 ("SONC","Surgical Oncology",5,[("Surgical Oncology",None)]),
 ("URO","Urology",5,[("Urology",None)]),
 ("CTVS","Cardiothoracic & Vascular Surgery",5,[("Super splty","M.Ch - Cardio Thoracic and Vascular Surgery")]),
 ("NSUR","Neurosurgery",5,[("Super splty","M.Ch - Neuro Surgery")]),
 ("PLAS","Plastic & Reconstructive Surgery",5,[("Super splty","M.Ch - Plastic Surgery/Plastic & Reconstructive Surgery")]),
 ("SGAS","Surgical Gastroenterology",5,[("Super splty","M.Ch - Surgical Gastroenterology/G.I. Surgery")]),
 ("PSUR","Paediatric Surgery",5,[("Super splty","Paediatric Surgery")]),
 ("VASC","Vascular Surgery",5,[("Super splty","Vascular Surgery")]),
 ("GONC","Gynaecological Oncology",5,[("Super splty","M.Ch - Gynaecological Oncology")]),
 ("ASLP","Audiology & Speech-Language Pathology",6,[("Audiology and Speech Language P",None)]),
 ("HADM","Hospital Administration",7,[]),
 ("BSTA","Biostatistics",7,[]),
]

def baseline(xlsx):
    import openpyxl, re, collections
    wb = openpyxl.load_workbook(xlsx, data_only=True)
    rows = collections.defaultdict(list)
    for ws in wb.worksheets:
        data = list(ws.iter_rows(values_only=True))
        h = next(i for i, r in enumerate(data) if r[0] == "Name of the Faculty")
        for r in data[h+1:]:
            if r[0] and r[1] and str(r[0]).strip():
                rows[(ws.title, str(r[2] or "").strip())].append(r)
    def has(r, i): return i < len(r) and r[i] not in (None, "") and str(r[i]).strip() not in ("-", "NA", "Nil", "nil")
    def cadre(d):
        d = d.lower()
        if "resident" in d: return "Residents"
        if "tutor" in d: return "Tutors"
        if "assoc" in d: return "Associate Prof"
        if "assist" in d: return "Assistant Prof"
        if "prof" in d: return "Professor"
        return "Other"
    out = {}
    for code, name, g, srcs in DEPTS:
        fac = []
        for sheet, unit in srcs:
            for (s, u), rs in rows.items():
                if s == sheet and (unit is None or u == unit): fac += rs
        areas, ids = [], []
        for r in fac:
            for i in (3, 4):
                if has(r, i): areas.append(re.sub(r"\s+", " ", str(r[i])).strip()[:90])
            if has(r, 5): ids.append(re.sub(r"\s+", " ", str(r[5])).strip()[:120])
        out[code] = dict(faculty=len(fac),
            cadre=dict(collections.Counter(cadre(str(r[1])) for r in fac)),
            priorityStated=sum(1 for r in fac if has(r, 3) or has(r, 4)),
            idStated=sum(1 for r in fac if has(r, 5)), collabStated=sum(1 for r in fac if has(r, 6)),
            areas=list(dict.fromkeys(areas))[:14], idAreas=list(dict.fromkeys(ids))[:6])
    return out

if __name__ == "__main__":
    root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
    xlsx = sys.argv[1] if len(sys.argv) > 1 else None
    base = baseline(xlsx) if xlsx else {}
    os.makedirs(os.path.join(root, "config"), exist_ok=True)
    schema = dict(version="2.0", years=YEARS, sections=[dict(id=s[0], title=s[1], kind=s[2], note=s[3]) for s in SECTIONS],
                  fields=F, domains=DOMAINS, metrics=M, bands=BANDS, support=[dict(code=c, l=l, channel=ch) for c, l, ch in SUPPORT])
    json.dump(schema, open(os.path.join(root, "config", "schema.json"), "w"), ensure_ascii=False, indent=1)
    inst = dict(
        name="Yenepoya Medical College", shortName="YMC",
        parent="Yenepoya (Deemed to be University), Mangaluru, Karnataka, India",
        office="Office of the Principal/Dean", committee="Research & Development Committee",
        exercise="Department-wise Research Assessment 2027", reference="Notice dated 19.11.2026",
        visitWindow=["2027-01-04", "2027-01-16"], reportDue="2027-01-30",
        logo="assets/logo.png", colors=dict(navy="#1B2A4A", orange="#F5A318", green="#7AC143", teal="#0E5F73"),
        groups=GROUPS, teams=6,
        departments=[dict(code=c, id=c.lower(), name=n, group=GROUPS[g], inMappingSheet=bool(s), **(base.get(c) or dict(faculty=0, cadre={}, priorityStated=0, idStated=0, collabStated=0, areas=[], idAreas=[])))
                     for c, n, g, s in DEPTS])
    json.dump(inst, open(os.path.join(root, "config", "institution.json"), "w"), ensure_ascii=False, indent=1)
    print(len(F), "fields;", len(M), "metrics;", len(DEPTS), "departments;",
          sum(d["faculty"] for d in inst["departments"]), "faculty in baseline")
    for d in inst["departments"]: print(f"{d['code']:5s} {d['faculty']:3d} {d['priorityStated']:3d} {d['name']}")
