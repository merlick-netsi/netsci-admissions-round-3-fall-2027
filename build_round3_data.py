"""
Build the data files for the Round 3 faculty review app (index.html).

Inputs
  - Round 2 analysis Excel: sheet "Top 40" (the 40 Round 3 candidates and their two
    Round 3 reviewers) and sheet "Individual Reviews" (Round 2 reader forms).
  - NETS Slate export (NETS Fall 2027 PhD Submitted ....xlsx): education, faculty
    of interest, references, ... joined on "Slate Application Ref ID".
  - Decision Review/PDFs_*/index.csv: Slate application GUIDs, for a direct
    "Review in Slate" link per applicant.

  - <bucket>/reports/*.md: per-applicant reports, for letters (who, affiliation,
    relationship, strength), relevant courses, quant coverage, programming level,
    research experience and papers.

Outputs (next to this script)
  - round3_candidates.csv   one row per candidate
  - round3_reviews.csv      Round 2 reviews of those candidates
  - round3_letters.csv      recommendation letters (no letter text)
  - round3_courses.csv      math/stats, programming/CS/ML and network-science courses
  - round3_quant.csv        coverage per quantitative area
  - round3_research.csv     research experience and papers

Deliberately NOT included: gender, citizenship, NUID, statement text.

Usage:
  ../.venv/bin/python build_round3_data.py "<path to Round 2 analysis .xlsx>"
"""
import csv, glob, re, sys
from pathlib import Path

import openpyxl

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
XLSX = Path(sys.argv[1]) if len(sys.argv) > 1 else sorted(Path.home().glob("Downloads/Round2_Faculty_Review_Analysis*.xlsx"))[-1]
EXPORT = sorted(ROOT.glob("NETS Fall 2027 PhD Submitted*.xlsx"))[-1]
SLATE_BASE = "77ad99eb-96c3-474d-ba07-dd461491d3ec"
SLATE_APP = "https://enroll.northeastern.edu/manage/reader/?r=%2fmanage%2freader&b=" + SLATE_BASE + "&id={}"

# Round 2 tiers as shown to Round 3 reviewers
TIER_LABELS = {"Admit Tier 1": "Shortlisted", "Admit Tier 2": "Conditional"}

# Short names in the Excel -> full names used in the reviewer list
FULL_NAMES = {  # official names from networkscienceinstitute.org/people
    "Ajitesh": "Ajitesh Srivastava",
    "Albert-Laszlo Barabasi": "Albert-László Barabási",
    "Dmitri Krioukov": "Dima Krioukov",
    "Nicholas Beauchamp": "Nick Beauchamp",
    "Istvan Kiss": "István Z. Kiss",
    "Samuel Scarpino": "Samuel V. Scarpino",
    "Sofia": "Andreia Sofia Teixeira",
}


def rows(ws):
    r = list(ws.iter_rows(values_only=True))
    return [dict(zip(r[0], x)) for x in r[1:] if any(v not in (None, "") for v in x)]


def s(x):
    if x is None:
        return ""
    if isinstance(x, float) and x.is_integer():
        x = int(x)
    return str(x).replace("_x000D_", "").replace("\r", "").strip()


# ---------------------------------------------------------------- report parsing
def md_table(block):
    """Rows of the first markdown table in block, as dicts keyed by header."""
    lines = [l for l in block.splitlines() if l.strip().startswith("|")]
    if len(lines) < 2:
        return []
    cells = lambda l: [c.strip() for c in l.strip().strip("|").split("|")]
    hdr = cells(lines[0])
    return [dict(zip(hdr, cells(l))) for l in lines[2:]]


def between(text, start, end_pat=r"\n#{2,3} "):
    i = text.find(start)
    if i < 0:
        return ""
    rest = text[i + len(start):]
    m = re.search(end_pat, rest)
    return rest[: m.start()] if m else rest


def clean(x):
    return re.sub(r"`", "", x or "").strip()


def split_strength(x):
    m = re.match(r"\s*(\w+)\s*(?:\((.*)\))?", x or "")
    return (m.group(1).lower(), (m.group(2) or "").strip()) if m else ("", "")


def letter_name(n):
    """Drop page references and 'current' from the writer label; keep 'earlier cycle, <date>'."""
    def fix(m):
        parts = [p.strip() for p in re.split(r"[;,]", m.group(1))]
        parts = [p for p in parts if p and p not in ("current", "not waived") and not re.search(r"\bpp?\.\s*\d", p)]
        return f" ({', '.join(parts)})" if parts else ""
    return re.sub(r"\s*\(([^()]*)\)", fix, n).strip()


def letters_from(md):
    out = []
    for r in md_table(between(md, "### B. Recommenders")):
        st, note = split_strength(clean(r.get("Support")))
        out.append({"Name": letter_name(clean(r.get("Recommender"))), "Affiliation": clean(r.get("Title, institution")),
                    "Relationship": clean(r.get("Relationship")), "Strength": st, "Strength Note": note})
    if out:
        return out
    # older report layout: "### 1.x Name (current letter, ...)" blocks
    for m in re.finditer(r"### 1\.\d+ (.+?)\n(.*?)(?=\n### |\n## )", md, re.S):
        head, body = m.group(1), m.group(2)
        if "earlier" in head.lower():
            continue
        g = lambda k: clean((re.search(rf"\*\*{k}:\*\*\s*(.+)", body) or [None, ""])[1])
        st, note = split_strength(g("Strength"))
        out.append({"Name": re.sub(r"\s*\(.*", "", head).replace("Dr. ", "").strip(), "Affiliation": g("Who"),
                    "Relationship": g("Relationship"), "Strength": st, "Strength Note": note})
    return out


AREAS = {"Mathematics & statistics": "Math & statistics",
         "Computer science, data science & ML": "Programming, CS & ML",
         "Network science": "Network science"}


def courses_from(md):
    sec = between(md, "## 2. Relevant courses", r"\n## ")
    out = []
    for head, label in AREAS.items():
        for r in md_table(between(sec, f"### {head}")):
            course = clean(r.get("Course"))
            if course and course.lower() != "none":
                out.append({"Area": label, "Course": course, "Institution": clean(r.get("Institution")),
                            "Term": clean(r.get("Term")), "Grade": clean(r.get("Grade"))})
    return out


def quant_from(md):
    out = []
    for r in md_table(between(md, "### A. Quantitative background")):
        area = clean(r.get("Area"))
        if area:
            out.append({"Area": area, "Coverage": clean(r.get("Coverage")).lower()})
    return out


def programming_from(md):
    m = re.search(r"\*\*Level: `?(\w+)`?\*\*\s*(\(.*?\))?", md)
    return (m.group(1), (m.group(2) or "").strip("() ")) if m else ("", "")


def research_from(md):
    out = []
    blk = between(md, "- **Research experience:**", r"\n- \*\*")
    for l in blk.splitlines():
        l = l.strip()
        if l.startswith("- "):
            out.append({"Kind": "experience", "Text": clean(l[2:]), "Venue": "", "Status": ""})
    if not out:  # older layout: one line in section 5
        m = re.search(r"\*\*Research experience:\*\*\s*(.+)", md)
        if m:
            for part in re.split(r"(?<=\))\.\s+|\.\s+(?=[A-Z])", m.group(1)):
                if part.strip():
                    out.append({"Kind": "experience", "Text": clean(part).rstrip("."), "Venue": "", "Status": ""})
    for r in md_table(between(md, "## 4. Papers", r"\n## |\n\*\*")):
        title = clean(r.get("Title") or r.get("Paper") or "")
        if title and title.lower() not in ("none", "—"):
            out.append({"Kind": "paper", "Text": title, "Authors": clean(r.get("Authors")),
                        "Venue": clean(r.get("Venue / year") or r.get("Venue, year") or r.get("Venue")),
                        "Status": clean(r.get("Status") or r.get("Status per CV"))})
    return out


def main():
    wb = openpyxl.load_workbook(XLSX, read_only=True, data_only=True)
    top = [r for r in rows(wb["Top 40"]) if r.get("Applicant ID")]
    reviews = rows(wb["Individual Reviews"])

    ex = {s(r["Slate Application Ref ID"]): r for r in rows(openpyxl.load_workbook(EXPORT, read_only=True)["Export"])}

    # Slate person ID -> application GUID (from the newest Reader download)
    guid_by_file = {}
    for idx in sorted(ROOT.glob("*/PDFs*/index.csv")):
        for r in csv.DictReader(open(idx, encoding="utf-8")):
            guid_by_file[r["file"][-12:-4]] = r["app_id"]
    person_to_key = {}
    for fs in ROOT.glob("*/summaries/fact_sheet.xlsx"):
        for r in rows(openpyxl.load_workbook(fs, read_only=True)["Applicants"]):
            person_to_key[s(r["Slate ID"]).zfill(9)] = s(r["File"])[-12:-4]

    for rep in ROOT.glob("*/reports/*.md"):  # buckets without a fact sheet
        m = re.search(r"\*\*Slate ID\*\* \| (\d+)", rep.read_text(encoding="utf-8")[:3000])
        if m:
            person_to_key.setdefault(m.group(1).zfill(9), rep.stem[-8:])

    report_by_key = {rep.stem[-8:]: rep for rep in ROOT.glob("*/reports/*.md") if not rep.name.startswith(".")}

    out, missing, no_report = [], [], []
    letters, courses, quant, research = [], [], [], []
    for r in top:
        app_id = s(r["Applicant ID"]).zfill(9)
        e = ex.get(app_id, {})
        if not e:
            missing.append(r["Applicant"])
        person = s(e.get("Slate Person Ref ID")).zfill(9)
        guid = guid_by_file.get(person_to_key.get(person, ""), "")
        rep = report_by_key.get(person_to_key.get(person, ""))
        md = rep.read_text(encoding="utf-8") if rep else ""
        if not rep:
            no_report.append(r["Applicant"])
        for lst, items in ((letters, letters_from(md)), (courses, courses_from(md)),
                           (quant, quant_from(md)), (research, research_from(md))):
            lst.extend({"Applicant ID": app_id, **x} for x in items)
        level, level_note = programming_from(md)
        revs = [FULL_NAMES.get(s(r[k]), s(r[k])) for k in ("Round 3 Reviewer 1", "Round 3 Reviewer 2") if s(r[k])]
        out.append({
            "Applicant ID": app_id,
            "Faculty Reviewers": "; ".join(revs),
            "Applicant": s(r["Applicant"]),
            "First": s(e.get("First")), "Preferred Name": s(e.get("Preferred Name")), "Last": s(e.get("Last")),
            "Round 2 Decision": TIER_LABELS.get(s(r["Round 2 Decision"]), s(r["Round 2 Decision"])),
            "Concentration": s(e.get("Concentration")),
            "Undergrad Institution": s(e.get("Undergrad Institution (Most Recent) - Name")),
            "Undergrad Degree": s(e.get("Undergrad Institution (Most Recent) - Degree")),
            "Undergrad Major": s(e.get("Undergrad Institution (Most Recent) - Major 1")),
            "Graduate Institution": s(e.get("Graduate Institution (Oldest) - Name")),
            "Graduate Degree": s(e.get("Graduate Institution (Oldest) - Degree")),
            "Graduate Major": s(e.get("Graduate Institution (Oldest) - Major 1")),
            "All Schools GPA": s(e.get("All Schools: GPA/Scale")),
            "Most recent Employer": s(e.get("Most recent Employer")),
            "Other fall 27 apps": s(e.get("Other fall 27 apps by program")),
            "Applied Before": s(e.get("Applied to Network Sci Before?")),
            "When Applied": s(e.get("When did you apply?")),
            "Faculty of Interest": s(e.get("Network Science Faculty Mentor")),
            "Faculty Contacted": s(e.get("Faculty contacted")),
            "Area of Interest": re.sub(r"\s*\(please describe\)", "", s(e.get("Area of Inteerest")), flags=re.I),
            "Roux": s(e.get("Roux faculty consideration")),
            "Thesis": s(e.get("Thesis summary")),
            "Programming Level": level, "Programming Note": level_note,
            "Suggested Reviewers": s(r.get("Suggested Reviewers (Edited based on Round 2 notes)") or
                                     next((v for k, v in r.items() if k and k.startswith("Suggested Reviewers")), "")),
            "Other Faculty Comments": s(r["Other Faculty Comments"]),
            "Overall AVG": s(r["Overall AVG"]), "Quant AVG": s(r["Quant AVG"]), "Background AVG": s(r["Background AVG"]),
            "Slate URL": SLATE_APP.format(guid) if guid else "",
        })

    ids = {o["Applicant ID"] for o in out}
    rv_out = [{
        "Applicant ID": s(r["Applicant ID"]).zfill(9), "Evaluator": s(r["Evaluator"]),
        "Overall": s(r["Overall Assessment Rating"]), "Rec": s(r["Rec"]),
        "Quant": s(r["Quant Foundation Rating"]), "Background": s(r["Background in Complementary Study Rating"]),
        "Strengths": s(r["Research Strengths"]), "Areas": s(r["Research Areas that need strengthening"]),
        "Lab": s(r["Admit to your Lab?"]), "Suggested": s(r["Suggested Reviewers"]), "Comments": s(r["Comments"]),
    } for r in reviews if s(r.get("Applicant ID")).zfill(9) in ids]

    for name, data in (("round3_candidates.csv", out), ("round3_reviews.csv", rv_out),
                       ("round3_letters.csv", letters), ("round3_courses.csv", courses),
                       ("round3_quant.csv", quant), ("round3_research.csv", research)):
        fields = list(dict.fromkeys(k for d in data for k in d))
        with open(HERE / name, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=fields, restval="")
            w.writeheader(); w.writerows(data)
    print(f"{len(out)} candidates, {len(rv_out)} Round 2 reviews; "
          f"{sum(1 for o in out if o['Slate URL'])} with a direct Slate link")
    print(f"{len(letters)} letters, {len(courses)} courses, {len(quant)} quant rows, "
          f"{sum(1 for x in research if x['Kind']=='experience')} research items, "
          f"{sum(1 for x in research if x['Kind']=='paper')} papers")
    if no_report:
        print("No report found:", no_report)
    if missing:
        print("Not found in the NETS export:", missing)


if __name__ == "__main__":
    main()
