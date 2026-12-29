"""Turns the NLSS IV and municipal poverty Excel files into CSVs for the website.
Put the .xlsx files in raw/ and run from the project folder:  python analysis/analysis.py
"""
import glob, re
import numpy as np, openpyxl, pandas as pd
from scipy import stats

PROVS = "Koshi Madhesh Bagmati Gandaki Lumbini Karnali Sudurpaschim".split()
PROV_NE = dict(zip("कोशी मधेश बागमती गण्डकी लुम्बिनी कर्णाली सुदूरपश्चिम".split(), PROVS))
DIST_NE = {a.replace("_", " "): b for a, b in zip(
    "ताप्लेजुङ संखुवासभा सोलुखुम्बु ओखलढुङ्गा खोटाङ भोजपुर धनकुटा तेह्रथुम पाँचथर इलाम झापा मोरङ सुनसरी उदयपुर सप्तरी सिराहा धनुषा महोत्तरी सर्लाही रौतहट बारा पर्सा दोलखा सिन्धुपालचोक रसुवा धादिङ नुवाकोट काठमाडौँ भक्तपुर ललितपुर काभ्रेपलानचोक रामेछाप सिन्धुली मकवानपुर चितवन गोरखा मनाङ मुस्ताङ म्याग्दी कास्की लमजुङ तनहुँ नवलपरासी_पूर्व स्याङजा पर्वत बाग्लुङ रुकुम_पूर्व रोल्पा प्यूठान गुल्मी अर्घाखाँची पाल्पा नवलपरासी_पश्चिम रुपन्देही कपिलवस्तु दाङ बाँके बर्दिया डोल्पा मुगु हुम्ला जुम्ला कालिकोट दैलेख जाजरकोट रुकुम_पश्चिम सल्यान सुर्खेत बाजुरा बझाङ दार्चुला बैतडी डडेलधुरा डोटी अछाम कैलाली कञ्चनपुर".split(),
    "Taplejung,Sankhuwasabha,Solukhumbu,Okhaldhunga,Khotang,Bhojpur,Dhankuta,Terhathum,Panchthar,Ilam,Jhapa,Morang,Sunsari,Udayapur,Saptari,Siraha,Dhanusha,Mahottari,Sarlahi,Rautahat,Bara,Parsa,Dolakha,Sindhupalchok,Rasuwa,Dhading,Nuwakot,Kathmandu,Bhaktapur,Lalitpur,Kavrepalanchok,Ramechhap,Sindhuli,Makwanpur,Chitwan,Gorkha,Manang,Mustang,Myagdi,Kaski,Lamjung,Tanahun,Nawalparasi East,Syangja,Parbat,Baglung,Rukum East,Rolpa,Pyuthan,Gulmi,Arghakhanchi,Palpa,Nawalparasi West,Rupandehi,Kapilvastu,Dang,Banke,Bardiya,Dolpa,Mugu,Humla,Jumla,Kalikot,Dailekh,Jajarkot,Rukum West,Salyan,Surkhet,Bajura,Bajhang,Darchula,Baitadi,Dadeldhura,Doti,Achham,Kailali,Kanchanpur".split(","))}

# key, chapter, sheet, table number, columns to add, title, unit
SPECS = [
('poverty_rate',3,'Table 3.4','3.4',[6],'Poverty rate (population below poverty line)','%'),
('hh_size',3,'Table 3.5','3.5',[1],'Average household size','persons'),
('pop_0_14',3,'Table3.1','3.1',[1,2,3],'Population aged 0-14 years','%'),
('pop_65plus',3,'Table3.1','3.1',[14],'Population aged 65 years and above','%'),
('female_head',3,'Table 3.6','3.6',[2],'Female-headed households','%'),
('walls_cement',4,'4.2','4.2',[2],'Households with cement-bonded brick/stone walls','%'),
('roof_concrete',4,'4.3','4.3',[2],'Households with concrete/cement roof','%'),
('water_piped',4,'4.7','4.7',[1,2],'Households with piped water (in or outside house)','%'),
('electricity',4,'4.8','4.8',[1],'Households with electricity','%'),
('internet',4,'4.8','4.8',[3],'Households with internet','%'),
('toilet',4,'4.8','4.8',[7],'Households with a toilet','%'),
('fuel_firewood',4,'4.9','4.10',[1],'Households cooking mainly with firewood','%'),
('fuel_lpg',4,'4.9','4.10',[2],'Households cooking mainly with LPG','%'),
('literacy_total',6,'6.1','6.1',[3],'Literacy rate, population 5+ years','%'),
('literacy_female',6,'6.1','6.1',[2],'Female literacy rate, 5+ years','%'),
('nar_secondary',6,'6.11','6.11',[6],'Net attendance rate, secondary level','%'),
('chronic_illness',7,'7.1','7.1',[3],'Population reporting chronic illness','%'),
('acute_illness',7,'7.5','7.5',[3],'Population reporting acute illness','%'),
('migrant',8,'8.1','8.1',[3],'Migrant population','%'),
('absentee',9,'Table 9.1','9.1',[7],'Absentees as share of total population','%'),
('agri_hh',10,'Table10.1','10.1',[1],'Agricultural households','%'),
('own_land',10,'Table10.5','10.5',[1],'Households with owned agricultural land','%'),
('goats',10,'Table10.14','10.14',[3],'Agricultural households keeping goats','%'),
('fertiliser',10,'Table 10.16','10.16',[2],'Agricultural households using fertiliser','%'),
]

sheets, mun_rows = {}, None
for path in glob.glob("raw/*.xlsx"):
    wb = openpyxl.load_workbook(path, data_only=True)
    if "Table_of_Tables" in wb.sheetnames:      # MICS workbook, not NLSS
        continue
    first = list(wb.worksheets[0].iter_rows(values_only=True))
    if any(r and str(r[0]).strip() == "सि. नं" for r in first[:5]):
        mun_rows = [r for r in first if isinstance(r[0], (int, float))]
        continue
    for ws in wb.worksheets:
        m = re.search(r"\d+\.\d+", ws.title)
        if m:
            sheets[m.group()] = list(ws.iter_rows(values_only=True))
assert mun_rows, "Municipal poverty workbook not found in raw/"

def value(sheet, name, cols):
    for r in sheets.get(sheet, []):
        if r[0] is not None and str(r[0]).strip() == name:
            return round(sum(float(r[c]) for c in cols), 2)
    return np.nan                                # missing stays missing

# 1. Province indicators (NLSS IV)
data, info = {}, []
for key, ch, sheet, table, cols, title, unit in SPECS:
    s = re.search(r"\d+\.\d+", sheet).group()
    if s not in sheets:
        continue
    data[key] = [value(s, p, cols) for p in ["Nepal"] + PROVS]
    info.append((key, title, unit, table))
ind = pd.DataFrame(data, index=pd.Index(["Nepal"] + PROVS, name="province"))
ind.to_csv("data/province.csv")
pd.DataFrame(info, columns=["key", "title", "unit", "table"]).to_csv("data/indicators.csv", index=False)

# 2. Local-level and district poverty (municipal estimates)
mun = pd.DataFrame(
    [(PROV_NE[r[1].strip()], DIST_NE[r[2].strip()], r[3].strip(), r[5], r[6], r[10], round(100 * r[7], 2))
     for r in mun_rows],
    columns=["province", "district", "name", "households", "population", "poor", "poverty_rate"])
mun.to_csv("data/municipality.csv", index=False)
dist = mun.groupby(["province", "district"], as_index=False)[["households", "population", "poor"]].sum()
dist["poor"] = dist.poor.round().astype(int)
dist["poverty_rate"] = (100 * dist.poor / dist.population).round(2)
dist.to_csv("data/district.csv", index=False)

# 3. Do district poverty rates differ between provinces? (Kruskal-Wallis test)
h, p = stats.kruskal(*[g.poverty_rate for _, g in dist.groupby("province")])

# 4. Rank correlation of each indicator with poverty (only 7 provinces: exploratory)
rows = []
for key, title, unit, table in info:
    if key == "poverty_rate" or "poverty_rate" not in ind:
        continue
    pair = ind.drop("Nepal")[["poverty_rate", key]].dropna()
    r, pv = stats.spearmanr(pair.poverty_rate, pair[key])
    rows.append((title, len(pair), round(r, 2), round(pv, 4)))
corr = pd.DataFrame(rows, columns=["indicator", "n", "rho", "p_value"]).sort_values("rho")
# Holm correction, because many tests are run at once
order = corr.p_value.sort_values()
adj = (order * np.arange(len(order), 0, -1)).cummax().clip(upper=1)
corr["p_holm"] = adj.round(4)
corr.to_csv("data/correlation.csv", index=False)

print(f"{len(mun)} local levels, {len(dist)} districts, {len(info)} indicators")
print(f"Kruskal-Wallis: H = {h:.2f}, p = {p:.2g}")
print(corr.to_string(index=False))
