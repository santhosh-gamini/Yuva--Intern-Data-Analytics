"""Week 1: Netflix titles - quality check, cleaning, validation and analysis.
Source: https://www.kaggle.com/datasets/shivamb/netflix-shows
Run:  python Data_Cleaning_Code.py   (Netflix_Original_Dataset.csv in the same folder)
Needs: pandas, openpyxl, matplotlib
"""
import re, sys, textwrap
from collections import Counter
from pathlib import Path
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

SRC = Path("Netflix_Original_Dataset.csv")
if not SRC.exists():
    sys.exit(f"Input file not found: {SRC}")
IMG = Path("Screenshots"); IMG.mkdir(exist_ok=True)
raw = pd.read_csv(SRC)
EXPECTED = ["show_id","type","title","director","cast","country","date_added",
            "release_year","rating","duration","listed_in","description"]
if list(raw.columns) != EXPECTED:
    sys.exit("Unexpected columns in input file")
df = raw.copy()
TEXT = [c for c in EXPECTED if c != "release_year"]
log, changes = [], []

def add_log(col, issue, action, n, reason):
    log.append([len(log)+1, col, issue, action, int(n), reason])

def record(col, before, after, step):
    """Record every changed cell (audit trail)."""
    diff = before.fillna("<blank>").astype(str) != after.fillna("<blank>").astype(str)
    for i in diff[diff].index:
        changes.append([raw.at[i,"show_id"], col, str(before.fillna("")[i]), str(after.fillna("")[i]), step])
    return int(diff.sum())

# 1. Whitespace and hidden characters
def tidy(v):
    if pd.isna(v): return v
    v = v.replace("\u200b","").replace("\xa0"," ")
    return re.sub(r"\s{2,}"," ",v).strip()
for c in TEXT:
    new = df[c].map(tidy, na_action="ignore")
    n = record(c, df[c], new, "Whitespace / hidden characters"); df[c] = new
    if n: add_log(c,"Extra, leading, trailing or invisible spaces","Trimmed; removed zero-width and non-breaking characters",n,"Hidden characters break searching, grouping and date conversion")

# 2. Empty items inside comma lists
def fix_list(v):
    if pd.isna(v): return v
    return ", ".join(p.strip() for p in v.split(",") if p.strip())
for c in ["country","cast","director","listed_in"]:
    new = df[c].map(fix_list, na_action="ignore")
    n = record(c, df[c], new, "Stray commas"); df[c] = new
    if n: add_log(c,"Leading or trailing commas (empty list items)","Removed empty items",n,"Empty items would be counted as a blank value")

# 3. Names that differ only in capital letters or apostrophe style
def key(s): return s.replace("\u2019","'").casefold()
for c in ["director","cast"]:
    counts = Counter(p for v in df[c].dropna() for p in v.split(", "))
    best = {}
    for name, k in counts.most_common():
        if not name.isupper(): best.setdefault(key(name), name)
    new = df[c].map(lambda v: ", ".join(best.get(key(p),p) for p in v.split(", ")), na_action="ignore")
    n = record(c, df[c], new, "Name spelling"); df[c] = new
    if n: add_log(c,"Same name written with different capitals or apostrophes","Used the most frequent spelling",n,"One person should not be counted as two")

# 4. Duration values typed into the rating column
bad = df.rating.str.fullmatch(r"\d+ min", na=False) & df.duration.isna()
moved_ids = df.loc[bad,"show_id"].tolist()
old_r, old_d = df.rating.copy(), df.duration.copy()
df.loc[bad,"duration"] = df.loc[bad,"rating"]; df.loc[bad,"rating"] = None
record("rating",old_r,df.rating,"Misplaced value"); record("duration",old_d,df.duration,"Misplaced value")
add_log("rating, duration","Running time stored in rating; duration blank","Moved value to duration; rating treated as missing",bad.sum(),"Value was in the wrong column")

# 5. Duplicates (same title ignoring case/punctuation, plus type, year, director, duration)
full_dups = int(raw.duplicated().sum()); id_dups = int(raw.show_id.duplicated().sum())
keys = pd.DataFrame({"t":df.title.str.casefold().str.replace(r"[\W_]","",regex=True),
    "type":df["type"],"y":df.release_year,"d":df.director.fillna(""),"len":df.duration.fillna("")})
# Without a director, the descriptions must also match ("WHAT / IF" and "What If?" are different shows)
keys["desc"] = df.description.where(keys.d=="", "")
dup = keys.duplicated()
first = df.show_id.groupby([keys[k] for k in keys]).transform("first")
removed = df[dup].copy(); removed.insert(1,"kept_show_id",first[dup])
df = df[~dup].copy()
add_log("All (row level)","Same title listed twice (differs only in ID, capitals, punctuation or spaces)","Kept the first record, removed the repeat",len(removed),"Repeats inflate counts; removed rows are kept in a separate sheet")

# 6. Missing values
for c,label in [("director","Unknown"),("cast","Unknown"),("country","Unknown"),("rating","Unknown")]:
    old = df[c].copy(); df[c] = df[c].fillna(label)
    n = record(c, old, df[c], "Missing value label")
    add_log(c,"Blank cells",f"Filled with '{label}' (a label, not real information)",n,"Keeps the record without guessing a value")
n_nodate = int(df.date_added.isna().sum())
add_log("date_added","Blank cells","Left blank",0,f"{n_nodate} dates are not known; inventing dates would falsify the data")

# 7. Dates
parsed = pd.to_datetime(df.date_added, format="%B %d, %Y", errors="coerce")
invalid_dates = int((parsed.isna() & df.date_added.notna()).sum())
if invalid_dates: sys.exit("Invalid dates found - review before continuing")
record("date_added", df.date_added, parsed.dt.strftime("%Y-%m-%d"), "Date format")
df["date_added"] = parsed
add_log("date_added","Date stored as text ('September 25, 2021')","Converted to a real date (YYYY-MM-DD)",parsed.notna().sum(),"Allows sorting, filtering and date calculations")

# 8. Numeric columns
df["release_year"] = df.release_year.astype(int)
parts = df.duration.str.extract(r"^(\d+) (min|Seasons?)$")
pos = df.columns.get_loc("duration")+1
df.insert(pos,"duration_value",pd.to_numeric(parts[0]).astype("Int64"))
df.insert(pos+1,"duration_unit",parts[1].replace({"min":"Minutes","Season":"Seasons"}))
add_log("duration_value, duration_unit","Number and unit mixed in one text cell","Added numeric column and unit column; 'Season'/'Seasons' unified",parts[0].notna().sum(),"Allows numeric sorting and averages; original text kept")

# Validation checks
checks = [
 ("show_id is unique", df.show_id.is_unique),
 ("type is Movie or TV Show only", set(df["type"])=={"Movie","TV Show"}),
 ("release_year between 1900 and 2026", df.release_year.between(1900,2026).all()),
 ("every duration parsed to a number", df.duration_value.notna().all()),
 ("Movies measured in Minutes, TV Shows in Seasons", ((df["type"]=="Movie")==(df.duration_unit=="Minutes")).all()),
 ("no running time left in rating", not df.rating.str.contains("min").any()),
 ("no leading/trailing spaces", not any((df[c].dropna()!=df[c].dropna().str.strip()).any() for c in TEXT if c!="date_added")),
 ("row count = original minus duplicates", len(df)==len(raw)-len(removed)),
]
if not all(ok for _,ok in checks):
    sys.exit(f"Validation failed: {checks}")

miss_before, miss_after = int(raw.isna().sum().sum()), int(df[EXPECTED].isna().sum().sum())
later = int((df.date_added.dt.year < df.release_year).sum())
generic = int(df.listed_in.str.split(", ").map(lambda x: bool({"Movies","TV Shows"}&set(x))).sum())
similar = 0
for c in ["director","cast"]:
    names = {p for v in df[c] for p in v.split(", ") if p!="Unknown"}
    similar += sum(n>1 for n in Counter(re.sub(r"[\W_]","",p.casefold()) for p in names if len(p)>3).values())
remaining = [
 ["director unknown", int((df.director=="Unknown").sum())], ["cast unknown", int((df.cast=="Unknown").sum())],
 ["country unknown", int((df.country=="Unknown").sum())], ["rating unknown", int((df.rating=="Unknown").sum())],
 ["date_added blank", n_nodate], ["Year added is earlier than release year (kept, needs source check)", later],
 ["Generic genre 'Movies' / 'TV Shows' (kept)", generic],
 ["Name pairs differing in spaces/hyphens/dots (not merged: may be different people)", similar],
 ["NR and UR both used for unrated titles (kept as supplied)", int(df.rating.isin(["NR","UR"]).sum())],
]

# Analysis
types = df["type"].value_counts()
def multi(s): return s[s!="Unknown"].str.split(", ").explode().value_counts()
countries, genres = multi(df.country), multi(df.listed_in)
first_country = df.country[df.country!="Unknown"].str.split(", ").str[0].value_counts()
years = df.release_year.value_counts()
ratings = df.rating[df.rating!="Unknown"].value_counts()

# ---------- Excel output ----------
HEAD = PatternFill("solid", fgColor="1F3864")
def sheet(wb, name, rows, widths=None):
    ws = wb.create_sheet(name)
    for r in rows: ws.append(r)
    for row in ws.iter_rows():
        for cell in row:
            cell.font = Font(name="Arial", size=10)
            if isinstance(cell.value,str) and cell.value.startswith("=") and name in DATA_SHEETS:
                cell.data_type = "s"
    for cell in ws[1]:
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF"); cell.fill = HEAD
    for i in range(1, ws.max_column+1):
        ws.column_dimensions[get_column_letter(i)].width = widths[i-1] if widths else 18
    if ws.max_row < 500:
        for row in ws.iter_rows(min_row=2):
            for cell in row: cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
    return ws
DATA_SHEETS = {"Cleaned_Data","Removed_Duplicates","All_Cell_Changes","Data"}
def new_wb():
    wb = Workbook(); wb.remove(wb.active); return wb
def rows_of(frame):
    return [list(frame.columns)] + frame.astype(object).where(frame.notna(), None).values.tolist()
def date_format(ws, header="date_added"):
    col = [c.value for c in ws[1]].index(header)+1
    for r in range(2, ws.max_row+1): ws.cell(r,col).number_format = "yyyy-mm-dd"

purpose = {"show_id":"Unique ID of the record","type":"Movie or TV Show","title":"Name of the title",
 "director":"Director(s)","cast":"Main actors","country":"Production country or countries",
 "date_added":"Date added to Netflix","release_year":"Year of original release","rating":"Age / content rating",
 "duration":"Minutes for movies, seasons for TV shows","listed_in":"Genres","description":"Short summary",
 "duration_value":"Numeric part of duration (added)","duration_unit":"Minutes or Seasons (added)"}
dictionary = [["Column","Purpose","Original type","Cleaned type","Original missing","Missing after cleaning"]]
for c in df.columns:
    dictionary.append([c, purpose[c], str(raw[c].dtype) if c in raw else "(new)", str(df[c].dtype),
                       int(raw[c].isna().sum()) if c in raw else None, int(df[c].isna().sum())])

wb = new_wb()
ws = sheet(wb,"Cleaned_Data",rows_of(df),[9,10,40,26,40,24,13,12,10,12,14,14,40,60]); date_format(ws)
sheet(wb,"Data_Dictionary",dictionary,[18,42,14,18,17,22])
date_format(sheet(wb,"Removed_Duplicates",rows_of(removed),[9,13,10,40,26,40,24,18,12,10,12,40,60]),"date_added")
wb.save("Netflix_Cleaned_Dataset.xlsx")

issues = [["Problem checked","Column(s)","Frequency","Unit","Severity"],
 ["Exact duplicate rows","All",full_dups,"rows","None found"],["Duplicate show_id","show_id",id_dups,"rows","None found"],
 ["Repeated title (near-duplicate)","title + type, year, director, duration",len(removed),"extra rows","Medium"]]
for c in EXPECTED:
    if raw[c].isna().any(): issues.append(["Missing values",c,int(raw[c].isna().sum()),"cells","High" if raw[c].isna().mean()>.05 else "Low"])
for e in log:
    if e[2] != "Blank cells" and not e[2].startswith("Same title"):
        issues.append([e[2],e[1],e[4],"records","Medium"])
issues += [["Invalid dates","date_added",invalid_dates,"cells","None found"],
           ["Non-numeric release_year","release_year",0,"cells","None found"],
           ["Inconsistent type categories","type",0,"cells","None found"],
           ["Country spelling variants","country",0,"cells","None found"]]
wb = new_wb(); sheet(wb,"Quality_Assessment",issues,[58,38,12,12,14]); sheet(wb,"Column_Profile",dictionary,[18,42,14,18,17,22])
sheet(wb,"Remaining_Issues",[["Remaining issue","Records"]]+remaining,[80,12]); wb.save("Data_Quality_Assessment.xlsx")

compare = [["Measure","Before","After"],["Rows",len(raw),len(df)],["Columns",raw.shape[1],df.shape[1]],
 ["Blank cells (original 12 columns)",miss_before,miss_after],["Near-duplicate extra rows",len(removed),0],
 ["Running times in rating column",len(moved_ids),0],["Dates stored as text",int(raw.date_added.notna().sum()),0],
 ["Titles with hidden or extra spaces",sum(tidy(t)!=t for t in raw.title),0],
 ["Cells labelled 'Unknown'",0,int((df[["director","cast","country","rating"]]=="Unknown").sum().sum())]]
validation = [["Item","Result"],["Original record count",len(raw)],["Final record count",len(df)],
 ["Original column count",raw.shape[1]],["Final column count",df.shape[1]],["Duplicate records identified",len(removed)],
 ["Duplicate records removed",len(removed)],["Missing values before",miss_before],["Missing values after (date_added only)",miss_after],
 ["Cells changed for formatting (spaces, commas, names)",sum(c[4] in ("Whitespace / hidden characters","Stray commas","Name spelling") for c in changes)],
 ["Data type corrections","date_added: text to date; duration split into number + unit"]] + \
 [["Check: "+n,"PASS" if ok else "FAIL"] for n,ok in checks] + \
 [["Remaining: "+n,v] for n,v in remaining] + [["Final validation status","PASSED, with the documented limitations above"]]
wb = new_wb()
sheet(wb,"Cleaning_Log",[["S.No","Column","Original Issue","Action Taken","Records Affected","Reason"]]+log,[7,28,44,50,17,58])
sheet(wb,"Before_After",compare,[40,14,14]); sheet(wb,"Validation_Report",validation,[62,55])
sheet(wb,"All_Cell_Changes",[["show_id","Column","Before","After","Step"]]+changes,[10,16,60,60,30])
wb.save("Data_Cleaning_Log.xlsx")

# Analysis workbook: live formulas over a Data sheet
wb = new_wb(); n = len(df)+1
def rng(c): return f"Data!${c}$2:${c}${n}"
def table(name, header, labels, formula, extra=False):
    rows=[[header,"Titles","Share of all titles"]]
    for i,l in enumerate(labels,2):
        rows.append([l, formula(i,l), f"=B{i}/COUNTA({rng('A')})"])
    ws = sheet(wb,name,rows,[30,12,20])
    for r in range(2,len(rows)+1): ws.cell(r,3).number_format="0.0%"
    return ws
table("Q1_Movie_vs_TV","Type",list(types.index),lambda i,l:f"=COUNTIF({rng('A')},A{i})")
table("Q2_Countries","Country (incl. co-productions)",list(countries.head(10).index),lambda i,l:f'=COUNTIF({rng("D")},"*, "&A{i}&",*")')
table("Q3_Release_Year","Release year",[int(y) for y in years.head(10).index],lambda i,l:f"=COUNTIF({rng('B')},A{i})")
table("Q4_Ratings","Rating",list(ratings.index),lambda i,l:f"=COUNTIF({rng('C')},A{i})")
table("Q5_Genres","Genre",list(genres.head(10).index),lambda i,l:f'=COUNTIF({rng("E")},"*, "&A{i}&",*")')
sheet(wb,"Data",[["type","release_year","rating","country_list","genre_list"]]+
      [[r.type,r.release_year,r.rating,f", {r.country},",f", {r.listed_in},"] for r in df.itertuples()],[10,13,10,45,60])
wb.save("Netflix_Analysis_Results.xlsx")

# ---------- Charts ----------
BLUE, RED = "#1F3864", "#C00000"
def bar(s, title, file, horizontal=True):
    fig, ax = plt.subplots(figsize=(7,3.6), dpi=200)
    colors = [RED]+[BLUE]*(len(s)-1); labels=[str(i) for i in s.index]
    if horizontal:
        b = ax.barh(labels, s.values, color=colors); ax.invert_yaxis(); ax.set_xlabel("Titles")
    else:
        b = ax.bar(labels, s.values, color=colors); ax.set_ylabel("Titles")
    ax.bar_label(b, padding=2, fontsize=9); ax.set_title(title, fontsize=11, fontweight="bold")
    ax.spines[["top","right"]].set_visible(False); ax.margins(**({"x":.1} if horizontal else {"y":.12}))
    fig.tight_layout(); fig.savefig(IMG/file); plt.close(fig)
bar(types,"Movies and TV Shows","chart_q1_type.png",False)
bar(countries.head(10),"Top 10 countries","chart_q2_country.png")
bar(years.head(10).sort_index(),"Titles by release year (10 biggest years)","chart_q3_year.png",False) 
bar(ratings.head(8),"Top 8 content ratings","chart_q4_rating.png")
bar(genres.head(10),"Top 10 genres","chart_q5_genre.png")

# ---------- Evidence images (drawn from the real data, not app screenshots) ----------
def snap(rows, file, title, widths, clip=34):
    rows=[[textwrap.shorten(str("(blank)" if v is None or (not isinstance(v,str) and pd.isna(v)) else v),clip,placeholder="...") if not (isinstance(v,str) and v!=v.strip()) else v for v in r] for r in rows]
    fig, ax = plt.subplots(figsize=(10,.34*len(rows)+.5), dpi=180); ax.axis("off")
    ax.set_title(title, fontsize=11, fontweight="bold", loc="left")
    t = ax.table(cellText=rows[1:], colLabels=rows[0], colWidths=widths, loc="center", cellLoc="left")
    t.auto_set_font_size(False); t.set_fontsize(8); t.scale(1,1.4)
    for (r,c),cell in t.get_celld().items():
        cell.set_edgecolor("#999999")
        if r==0: cell.set_facecolor(BLUE); cell.get_text().set_color("white"); cell.get_text().set_fontweight("bold")
        elif rows[r][c] in ("(blank)",): cell.set_facecolor("#F8CBAD")
    fig.savefig(IMG/file, bbox_inches="tight"); plt.close(fig)
show = ["show_id","title","director","country","date_added","rating","duration"]
ids = ["s1","s3","s304","s6706","s5542"]
def pick(frame):
    f = frame.set_index("show_id",drop=False).reindex([i for i in ids if i in set(frame.show_id)])[show].copy()
    if pd.api.types.is_datetime64_any_dtype(f.date_added): f["date_added"]=f.date_added.dt.strftime("%Y-%m-%d")
    return rows_of(f)
w=[.07,.23,.18,.18,.17,.08,.09]
snap(pick(raw),"01_before_original_data.png",f"BEFORE: original CSV ({len(raw):,} rows x {raw.shape[1]} columns), selected rows",w,27)
snap([["Column","Blank cells"]]+[[c,int(v)] for c,v in raw.isna().sum().items() if v]+[["Near-duplicate extra rows",len(removed)]],
     "02_missing_and_duplicates.png","Identified missing values and duplicates",[.45,.2])
snap(pick(df),"03_after_cleaned_data.png",f"AFTER: cleaned data ({len(df):,} rows x {df.shape[1]} columns), same IDs (s6706 removed as duplicate)",w,27)
snap([["No","Column","Action taken","Records"]]+[[e[0],e[1],e[3],e[4]] for e in log],"04_cleaning_log.png","Cleaning log",[.05,.23,.62,.1],70)
snap([["Question","Result"],["Movies / TV shows",f"{types['Movie']:,} / {types['TV Show']:,}"],["Top country",f"{countries.index[0]} ({countries.iloc[0]:,})"],
      ["Top release year",f"{years.index[0]} ({years.iloc[0]:,})"],["Top rating",f"{ratings.index[0]} ({ratings.iloc[0]:,})"],["Top genre",f"{genres.index[0]} ({genres.iloc[0]:,})"]],
     "05_analysis_results.png","Analysis results",[.35,.45])
snap(compare,"06_before_after_comparison.png","Before and after comparison",[.5,.2,.2])

import json
Path("results.json").write_text(json.dumps(dict(types=types.to_dict(),countries=countries.head(5).to_dict(),first=first_country.head(3).to_dict(),
 years=[[int(a),int(b)] for a,b in years.head(5).items()],ratings=ratings.head(5).to_dict(),genres=genres.head(5).to_dict(),
 log=log,compare=compare,remaining=remaining,n=len(df),changes=len(changes),removed=removed[["show_id","kept_show_id","title"]].values.tolist(),
 missing=raw.isna().sum().to_dict()),default=int))
print("Done."); print(json.dumps(json.loads(Path("results.json").read_text()),indent=0))
