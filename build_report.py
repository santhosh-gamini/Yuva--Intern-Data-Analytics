"""Builds Week1_Internship_Report.docx from results.json (run after Data_Cleaning_Code.py)."""
import json
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
r = json.load(open("results.json")); n = r["n"]; NAVY = RGBColor(0x1F,0x38,0x64)
d = Document()
s = d.sections[0]; s.page_width, s.page_height = Inches(8.27), Inches(11.69)
s.left_margin = s.right_margin = Inches(.8); s.top_margin = s.bottom_margin = Inches(.6)
st = d.styles["Normal"]; st.font.name = "Arial"; st.font.size = Pt(10.5); st.paragraph_format.space_after = Pt(4)
for name, size in [("Title",17),("Heading 1",13),("Heading 2",11)]:
    h = d.styles[name]; h.font.name = "Arial"; h.font.size = Pt(size); h.font.color.rgb = NAVY; h.font.bold = True
    f = h.element.rPr.find(qn("w:rFonts"))
    for a in list(f.attrib): 
        if "Theme" in a: del f.attrib[a]
    h.paragraph_format.space_before = Pt(7); h.paragraph_format.space_after = Pt(3)
H = lambda t, l=1: d.add_heading(t, l)
P = d.add_paragraph
B = lambda t: d.add_paragraph(t, style="List Bullet")
def shade(c, color):
    x = OxmlElement("w:shd"); x.set(qn("w:val"),"clear"); x.set(qn("w:fill"),color); c._tc.get_or_add_tcPr().append(x)
def table(rows, widths):
    t = d.add_table(rows=len(rows), cols=len(rows[0])); t.style = "Table Grid"; t.autofit = False
    for i,row in enumerate(rows):
        for j,v in enumerate(row):
            c = t.cell(i,j); c.width = Inches(widths[j]); c.text = str(v)
            p = c.paragraphs[0]; p.paragraph_format.space_after = 0; p.runs[0].font.size = Pt(9)
            if i == 0: p.runs[0].font.bold = True; shade(c,"D9E2F3")
        pr = t.rows[i]._tr.get_or_add_trPr(); pr.append(OxmlElement("w:cantSplit"))
        if i == 0: pr.append(OxmlElement("w:tblHeader"))
def img(f, w, caption):
    d.add_picture(f"Screenshots/{f}", width=Inches(w))
    d.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER; d.paragraphs[-1].paragraph_format.keep_with_next = True
    c = P(); c.alignment = WD_ALIGN_PARAGRAPH.CENTER; x = c.add_run(caption); x.italic = True; x.font.size = Pt(8.5)
pct = lambda v: f"{v/n:.1%}"

d.add_heading("Netflix Movies and TV Shows: Dataset Cleaning and Analysis", 0)
P("Yuva Intern Internship | Week 1: Find and Clean the Data | Submitted by: Ompriya Ramavath")
H("1. Introduction and Objectives")
P("Raw data often has blanks, repeats and formatting problems that lead to wrong answers. This project takes a public Netflix catalogue, makes it ready for analysis and answers five questions. The objectives were to check data quality, clean the data without losing valid information, record every change and report the results.")
H("2. Dataset Source and Description")
P("Source: Netflix Movies and TV Shows, shared on Kaggle by Shivam Bansal (user shivamb): https://www.kaggle.com/datasets/shivamb/netflix-shows")
P(f"The dataset lists movies and TV shows on Netflix. Each row is one title. It gives the type, title, director, cast and country. It also records the date added, release year, age rating, duration, genres and a short description. The original file has 8,807 rows and 12 columns; the cleaned file has {n:,} rows and 14 columns. Release years run from 1925 to 2021, and the latest date added is 25 September 2021, so the results describe the catalogue only up to then.")
table([["Columns","Data type","Purpose"],["show_id, type, title","Text","Record ID, Movie or TV Show, name"],
 ["director, cast, country","Text (lists)","People involved and production country"],["date_added","Text, now Date","When added to Netflix"],
 ["release_year","Whole number","Year of original release"],["rating, duration","Text","Age rating; minutes or seasons"],
 ["listed_in, description","Text","Genres and summary"]],[2.1,1.25,3.3])
H("3. Initial Data Quality Assessment")
table([["Problem found","Frequency"],["Blank director / cast / country cells","2,634 / 825 / 831"],["Blank date_added / rating / duration cells","10 / 4 / 3"],
 ["Running time typed into the rating column","3 records"],["Near-duplicate titles (exact-match check found none)","5 extra rows"],
 ["Titles with hidden or extra spaces; dates with extra spaces","13 titles; 88 dates"],["Country lists with stray commas","7 records"],
 ["Invalid dates or non-numeric release years","None"]],[4.6,2.05])

H("4. Data Cleaning Methodology")
P("The work was done in Python with Pandas, and the results were saved to Excel. The original CSV was not changed. The steps were:")
for t in ["Text: removed extra, leading, trailing and invisible spaces, and empty items in comma-separated lists.",
 "Spelling: unified director and cast names that differed only in capital letters or apostrophe style (4 director and 19 cast records). Names differing in spaces or hyphens were left, as they may be different people.",
 "Misplaced values: moved 3 running times from rating to duration.",
 "Duplicates: removed 5 rows where title (ignoring case and punctuation), type, release year, director and duration matched. Where the director was blank, the description also had to match. The first record was kept and removed rows are saved separately.",
 "Missing values: blank director, cast, country and rating cells were labelled Unknown. No values were guessed. The 10 unknown dates stay blank.",
 "Dates: converted text such as “September 25, 2021” to real dates in YYYY-MM-DD format.",
 "Numbers: split duration into a numeric column and a unit column (Minutes or Seasons). release_year was already a whole number.",
 "Validation: confirmed unique IDs, only two title types, sensible years, matching duration units and the expected row count. All checks passed."]: B(t)
H("Cleaning Log Summary", 2)
log = r["log"]; got = lambda col, start: next(e[4] for e in log if e[1]==col and e[2].startswith(start))
table([["Change","Records affected"],["Spaces cleaned (title / cast / date_added / description)","13 / 8 / 88 / 16"],
 ["Stray commas removed","7"],["Name spelling unified (director / cast)","4 / 19"],["Rating and duration corrected","3"],["Duplicates removed","5"],
 ["Labelled Unknown (director / cast / country / rating)","2,633 / 825 / 831 / 7"],["Dates converted",f"{got('date_added','Date stored'):,}"],["Duration split",f"{n:,}"]],[4.6,2.05])
P("The accompanying Data_Cleaning_Log.xlsx gives the reason for each step and lists every changed cell with its old and new value.")

H("5. Before-and-After Comparison")
table(r["compare"],[3.7,1.45,1.5])
P("Note: the fall in blank cells is mainly because blanks are now labelled Unknown. It does not mean the missing information was recovered.")
img("01_before_original_data.png",5.7,"Figure 1: Before cleaning (image generated from the original CSV)")
img("03_after_cleaned_data.png",5.7,"Figure 2: After cleaning (image generated from the cleaned data)")

H("6. Five Questions and Results")
t = r["types"]; top = lambda k: list(r[k].items())
(c1,c1n),(c2,c2n) = top("countries")[:2]; y,yn = r["years"][0]; (rt,rn),(rt2,rn2) = top("ratings")[:2]; g = top("genres")[:3]
table([["Question and method","Actual result","Interpretation"],
 ["Q1. How many movies and TV shows are available? Counted rows by type.",f"Movies {t['Movie']:,} ({pct(t['Movie'])}); TV shows {t['TV Show']:,} ({pct(t['TV Show'])})","Movies are over two thirds of the catalogue."],
 ["Q2. Which country contributed the most titles? Split multi-country cells; Unknown excluded.",f"{c1} {c1n:,} ({pct(c1n)}); {c2} {c2n:,}","The US also leads if only the first listed country is counted."],
 ["Q3. Which year has the most released titles? Counted by release_year.",f"{y}: {yn:,} ({pct(yn)})","2021 is lower partly because the data stops in September."],
 ["Q4. Which rating appears most often? Counted ratings; Unknown excluded.",f"{rt} {rn:,} ({pct(rn)}); {rt2} {rn2:,}","Mature and teen content is the most common."],
 ["Q5. Which genres are most common? Split the genre list.","; ".join(f"{k} {v:,}" for k,v in g),"A title can have several genres."]],[2.75,1.95,1.95])
files = ["chart_q1_type.png","chart_q2_country.png","chart_q3_year.png","chart_q4_rating.png","chart_q5_genre.png"]
grid = d.add_table(rows=3, cols=2); grid.autofit = False
for i,f in enumerate(files):
    c = grid.cell(i//2,i%2); c.width = Inches(3.33); p = c.paragraphs[0]; p.paragraph_format.space_after = 0
    p.add_run().add_picture(f"Screenshots/{f}", width=Inches(2.95))
x = grid.cell(2,1); x.width = Inches(3.33); x.text = "Charts for Q1 to Q5. Full tables with formulas are in Netflix_Analysis_Results.xlsx."
x.paragraphs[0].runs[0].font.size = Pt(9)
H("7. Key Findings")
B("The catalogue is mostly movies, with the United States and India as the largest contributors.")
B("Most titles were released from 2016 to 2020, and mature and teen ratings (TV-MA, TV-14) are the most common.")
H("8. Learning Outcomes and Challenges")
P("This project showed how to profile data before changing it, keep an audit trail and check results with formulas.")
B("Exact duplicate checks were not enough. A looser rule also matched two different shows, “WHAT / IF” and “What If?”, so the rule was tightened.")
B("Much director, cast and country information is missing and cannot be recovered from this file.")
B("14 titles show a year added earlier than the release year. They were kept and flagged because the source cannot be verified from the data.")
B("Some labels remain inconsistent in the source, such as NR and UR ratings and the generic genres “Movies” and “TV Shows”.")
H("9. Conclusion")
P("The data is now consistent, documented and ready for analysis, with its remaining limits stated clearly.")
H("10. Cleaned Data Sheet Link")
P("[Paste your Google Sheets share link here]")

p = s.footer.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.add_run("Page ")
f = OxmlElement("w:fldSimple"); f.set(qn("w:instr"),"PAGE"); x = OxmlElement("w:r"); t = OxmlElement("w:t"); t.text="1"; x.append(t); f.append(x); p._p.append(f)
d.save("Week1_Internship_Report.docx")
