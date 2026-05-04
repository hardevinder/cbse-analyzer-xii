import streamlit as st
import pandas as pd
import re
import io
import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
import numpy as np
import uuid
import os
import datetime
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import io
import re
from PIL import Image, ImageDraw, ImageFont, ImageColor

# -------------------------------
# Top Margin Constant for PPT Slides
# -------------------------------
TOP_MARGIN = Inches(0.3)
# -------------------------------
# Branding and Page Setup
# -------------------------------
st.set_page_config(
    page_title="EduBridge – CBSE Analyzer",
    layout="wide",
    page_icon="📊"
)

# Display logo and custom header
st.image("edubridge-logo.png", width=200)

# -------------------------------
# Color Scheme (EduBridge Branding)
# -------------------------------
COLOR_SCHEME = {
    "top_bar": RGBColor(255, 106, 0),       # Orange
    "text": RGBColor(255, 255, 255),         # White
    "card1": RGBColor(0, 204, 102),          # Green
    "card2": RGBColor(255, 193, 7),          # Yellow
    "card3": RGBColor(220, 53, 69),          # Red
    "card4": RGBColor(102, 178, 255),        # Light Blue
    "card5": RGBColor(153, 51, 255),         # Purple
    "card6": RGBColor(255, 102, 0),          # Orange
    "button": RGBColor(33, 37, 41),          # Dark Gray for button
    "bottom_bar": RGBColor(255, 106, 0),     # Orange
    "table_header_medical": RGBColor(0, 204, 102),
    "table_header_non_medical": RGBColor(255, 193, 7),
    "table_header_commerce": RGBColor(220, 53, 69),
    "table_header_arts": RGBColor(102, 178, 255),
    "table_header_unknown": RGBColor(153, 51, 255)
}

# Define a color palette for pie charts
PIE_COLORS = ['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd', 
              '#8c564b', '#e377c2', '#7f7f7f', '#bcbd22', '#17becf']


st.markdown("""
<style>
/* style every download button in the app */
.stDownloadButton button {
    background-color: #ff6a00 !important;
    color: white !important;
    border-radius: 5px !important;
    padding: 0.5em 1em !important;
}
/* if you want a hover effect */
.stDownloadButton button:hover {
    background-color: #e65a00 !important;
}
</style>
""", unsafe_allow_html=True)


# -------------------------------
# Initial Page Setup
# -------------------------------
# st.set_page_config(page_title="CBSE Result Dashboard", layout="wide")
st.title("📄 CBSE Result Dashboard")
st.markdown("""
Upload the official `.TXT` result file to view the full result sheet, overall summary, 
top performers, subject-wise details, and download reports in Excel, CSV, and PPTX formats.
""")

# === At the very end of your script, after everything else ===
footer_html = """
<style>
.footer {
    position: fixed;
    left: 0;
    bottom: 0;
    width: 100%;
    background-color: #ff6a00;
    color: white;
    text-align: center;
    padding: 8px 0;
    font-size: 0.9em;
    z-index: 100;
}
</style>
<div class="footer">
    Powered by EduBridge &nbsp;|&nbsp;
    <a href="https://edubridgeerp.in" target="_blank" style="color: white; text-decoration: underline;">
        Visit us at edubridgeerp.in
    </a>
</div>
"""

st.markdown(footer_html, unsafe_allow_html=True)

# -------------------------------
# Subject Mapping and Maximum Marks
# -------------------------------
SUBJECT_MAP = {
    # Languages
    "001": "English Elective", "002": "Hindi Elective", "003": "Urdu Elective", 
    "022": "Sanskrit Elective", "101": "Assamese", "102": "Bengali", "103": "Gujarati",
    "104": "Punjabi", "105": "Sindhi", "106": "Tamil", "107": "Telugu", "108": "Odia",
    "109": "Malayalam", "110": "Kannada", "111": "Marathi", "112": "Konkani", 
    "113": "Manipuri", "114": "Kashmiri", "115": "Bodo", "116": "Mizo", 
    "117": "Tangkhul", "118": "Nepali", "119": "Bhutia", "120": "Limboo", 
    "121": "Lepcha", "122": "Sanskrit Core", "123": "Rai", "124": "Gurung", 
    "125": "Tamang", "126": "Sherpa", "127": "French", "128": "German", 
    "129": "Russian", "130": "Spanish", "131": "Tibetan", "132": "Persian", 
    "133": "Arabic", "134": "Portuguese", "133": "Japanese", "301": "English Core", 
    "302": "Hindi Core", "303": "Urdu Core",

    # Academic Electives
    "027": "History", "028": "Political Science", "029": "Geography", 
    "030": "Economics", "031": "Carnatic Music (Vocal)", "032": "Carnatic Music (Instrumental)", 
    "033": "Carnatic Music (Percussion)", "034": "Hindustani Music (Vocal)", 
    "033": "Hindustani Music (Instrumental)", "036": "Hindustani Music (Percussion)", 
    "037": "Psychology", "038": "Mathematics (Basic)", "039": "Sociology", 
    "040": "Philosophy", "041": "Mathematics", "042": "Physics", "043": "Chemistry", 
    "044": "Biology", "045": "Biotechnology", "046": "Engineering Graphics", 
    "048": "Physical Education", "049": "Painting", "050": "Graphics", 
    "051": "Sculpture", "052": "Applied/Commercial Art", "053": "Fashion Studies", 
    "054": "Business Studies", "055": "Accountancy", "056": "Kathak Dance", 
    "057": "Bharatanatyam Dance", "058": "Kuchipudi Dance", "059": "Odissi Dance", 
    "060": "Manipuri Dance", "061": "Kathakali Dance", "062": "Mohiniyattam Dance", 
    "064": "Home Science", "065": "Informatics Practices", "066": "Entrepreneurship", 
    "067": "Multimedia", "068": "Agriculture", "069": "Creative Writing & Translation Studies", 
    "070": "Heritage Crafts", "071": "Mass Media Studies", "072": "Knowledge Traditions & Practices of India", 
    "073": "Legal Studies", "074": "National Cadet Corps (NCC)", "075": "Human Rights and Gender Studies", 
    "076": "Theatre Studies", "077": "Library and Information Science", "078": "Music Production",

    # Vocational and Other Subjects
    "802": "Information Technology", "803": "Web Application", "804": "Automotive", 
    "805": "Financial Markets Management", "806": "Tourism", "807": "Beauty & Wellness", 
    "808": "Agriculture (Vocational)", "809": "Food Production", "810": "Front Office Operations", 
    "811": "Banking", "812": "Marketing", "813": "Health Care", "814": "Insurance", 
    "815": "Horticulture", "816": "Typography & Computer Application", "817": "Geospatial Technology", 
    "818": "Electrical Technology", "819": "Electronics Technology", "820": "Air Conditioning & Refrigeration", 
    "821": "Textile Design", "822": "Taxation", "823": "Cost Accounting", 
    "824": "Office Procedures & Practices", "825": "Shorthand (English)", 
    "826": "Shorthand (Hindi)", "827": "Salesmanship", "828": "Medical Diagnostics", 
    "829": "Textile Chemical Processing", "830": "Design", "831": "Retail", 
    "832": "Music Aesthetics", "833": "Business Administration", "834": "Food Nutrition & Dietetics", 
    "833": "Mass Media Studies (Vocational)", "836": "Library Systems & Resource Management", 
    "837": "Yoga", "838": "Early Childhood Care & Education", "839": "Artificial Intelligence", 
    "840": "Data Science", "841": "Applied Mathematics", "842": "Robotics", 
    "843": "Artificial Intelligence (New)", "844": "Data Science (New)", 
    "845": "Business Analytics", "846": "Aeronautical Science", "083": "Computer Science", "035": "Music(I)" 
}

SUBJECT_MAX_MARKS = {
    # Languages (Typically 100 marks, split as 80 theory + 20 internal/project)
    "English Elective": 100, "Hindi Elective": 100, "Urdu Elective": 100, 
    "Sanskrit Elective": 100, "Assamese": 100, "Bengali": 100, "Gujarati": 100,
    "Punjabi": 100, "Sindhi": 100, "Tamil": 100, "Telugu": 100, "Odia": 100,
    "Malayalam": 100, "Kannada": 100, "Marathi": 100, "Konkani": 100, 
    "Manipuri": 100, "Kashmiri": 100, "Bodo": 100, "Mizo": 100, 
    "Tangkhul": 100, "Nepali": 100, "Bhutia": 100, "Limboo": 100, 
    "Lepcha": 100, "Sanskrit Core": 100, "Rai": 100, "Gurung": 100, 
    "Tamang": 100, "Sherpa": 100, "French": 100, "German": 100, 
    "Russian": 100, "Spanish": 100, "Tibetan": 100, "Persian": 100, 
    "Arabic": 100, "Portuguese": 100, "Japanese": 100, "English Core": 100, 
    "Hindi Core": 100, "Urdu Core": 100,

    # Academic Electives
    "History": 100, "Political Science": 100, "Geography": 100, 
    "Economics": 100, "Carnatic Music (Vocal)": 100, "Carnatic Music (Instrumental)": 100, 
    "Carnatic Music (Percussion)": 100, "Hindustani Music (Vocal)": 100, 
    "Hindustani Music (Instrumental)": 100, "Hindustani Music (Percussion)": 100, 
    "Psychology": 100, "Mathematics (Basic)": 100, "Sociology": 100, 
    "Philosophy": 100, "Mathematics": 100, "Physics": 100, "Chemistry": 100, 
    "Biology": 100, "Biotechnology": 100, "Engineering Graphics": 100, 
    "Physical Education": 100, "Painting": 100, "Graphics": 100, 
    "Sculpture": 100, "Applied/Commercial Art": 100, "Fashion Studies": 100, 
    "Business Studies": 100, "Accountancy": 100, "Kathak Dance": 100, 
    "Bharatanatyam Dance": 100, "Kuchipudi Dance": 100, "Odissi Dance": 100, 
    "Manipuri Dance": 100, "Kathakali Dance": 100, "Mohiniyattam Dance": 100, 
    "Home Science": 100, "Informatics Practices": 100, "Entrepreneurship": 100, 
    "Multimedia": 100, "Agriculture": 100, "Creative Writing & Translation Studies": 100, 
    "Heritage Crafts": 100, "Mass Media Studies": 100, "Knowledge Traditions & Practices of India": 100, 
    "Legal Studies": 100, "National Cadet Corps (NCC)": 100, "Human Rights and Gender Studies": 100, 
    "Theatre Studies": 100, "Library and Information Science": 100, "Music Production": 100,

    # Vocational and Other Subjects
    "Information Technology": 100, "Web Application": 100, "Automotive": 100, 
    "Financial Markets Management": 100, "Tourism": 100, "Beauty & Wellness": 100, 
    "Agriculture (Vocational)": 100, "Food Production": 100, "Front Office Operations": 100, 
    "Banking": 100, "Marketing": 100, "Health Care": 100, "Insurance": 100, 
    "Horticulture": 100, "Typography & Computer Application": 100, "Geospatial Technology": 100, 
    "Electrical Technology": 100, "Electronics Technology": 100, "Air Conditioning & Refrigeration": 100, 
    "Textile Design": 100, "Taxation": 100, "Cost Accounting": 100, 
    "Office Procedures & Practices": 100, "Shorthand (English)": 100, 
    "Shorthand (Hindi)": 100, "Salesmanship": 100, "Medical Diagnostics": 100, 
    "Textile Chemical Processing": 100, "Design": 100, "Retail": 100, 
    "Music Aesthetics": 100, "Business Administration": 100, "Food Nutrition & Dietetics": 100, 
    "Mass Media Studies (Vocational)": 100, "Library Systems & Resource Management": 100, 
    "Yoga": 100, "Early Childhood Care & Education": 100, "Artificial Intelligence": 100, 
    "Data Science": 100, "Applied Mathematics": 100, "Robotics": 100, 
    "Business Analytics": 100, "Aeronautical Science": 100, "Computer Science": 100
}


def save_uploaded_file(uploaded_file, stream="Unknown", school_name="Unknown"):
    os.makedirs("uploaded_files", exist_ok=True)
    school_safe = school_name.replace(" ", "_").replace("/", "_")
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"{timestamp}_{school_safe}_{stream}.txt"
    filepath = os.path.join("uploaded_files", filename)

    with open(filepath, "wb") as f:
        f.write(uploaded_file.getbuffer())

    return filepath

# -------------------------------
# Utility Functions
# -------------------------------
def detect_stream(subject_codes):
    subs = set(subject_codes)
    if {"042", "043"}.issubset(subs):
        if "044" in subs:
            return "Medical"
        elif "041" in subs:
            return "Non-Medical"
        return "Science"
    elif "054" in subs and ("030" in subs or "033" in subs):
        return "Commerce"
    elif {"027", "028", "037"}.intersection(subs):
        return "Arts"
    else:
        return "Unknown"

def generate_excel(df, sheet_name="Sheet1", school_name="Your School Name",
                   stream="Stream: All Streams", session="Session: 2025-26"):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        df.to_excel(writer, sheet_name=sheet_name, startrow=2, index=False)
        workbook = writer.book
        worksheet = writer.sheets[sheet_name]
        
        # Formatting
        title_format = workbook.add_format({
            'bold': True, 'align': 'center', 'valign': 'vcenter',
            'font_size': 16, 'border': 2
        })
        sub_title_format = workbook.add_format({
            'bold': True, 'align': 'center', 'valign': 'vcenter',
            'font_size': 12, 'border': 2
        })
        header_format = workbook.add_format({
            'bold': True, 'text_wrap': True, 'valign': 'top',
            'fg_color': '#D7E4BC', 'border': 1
        })

        # Merge and write headers
        num_cols = len(df.columns)
        worksheet.merge_range(0, 0, 0, num_cols - 1, school_name, title_format)
        mid_point = (num_cols // 2) - 1
        worksheet.merge_range(1, 0, 1, mid_point, stream, sub_title_format)
        worksheet.merge_range(1, mid_point + 1, 1, num_cols - 1, session, sub_title_format)

        # Header styling
        for col_num, col_name in enumerate(df.columns):
            worksheet.write(2, col_num, col_name, header_format)
            col_width = max(df[col_name].astype(str).apply(len).max(), len(col_name)) + 2
            worksheet.set_column(col_num, col_num, col_width)

        # ✅ Freeze header rows
        worksheet.freeze_panes(3, 2)

    return output.getvalue()


def safe_int(value):
    try:
        return int(value)
    except (ValueError, TypeError):
        return 0

def parse_cbse_file(content):
    school_match = re.search(r"SCHOOL\s+:\s+-\s+\d+\s+(.+)", content)
    school_name = school_match.group(1).strip() if school_match else "Unknown School"
    lines = content.splitlines()
    
    # Extract total candidates, pass count, comptt, and essential repeat from any line
    total_candidates = 0
    pass_count = 0
    comptt = 0
    essential_repeat = 0
    for line in lines:
        line = line.strip()
        if line:
            # Primary regex: flexible for spacing, optional colons, case-insensitive
            summary_match = re.search(
                r"(?i)TOTAL\s*CANDIDATES\s*:?\s*(\d+)\s*TOTAL\s*PASS\s*:?\s*(\d+)\s*TOTAL\s*COMPTT\.?\s*:?\s*(\d+)\s*TOTAL\s*ESSENTIAL\s*REPEAT\s*:?\s*(\d+)",
                line
            )
            if summary_match:
                total_candidates = int(summary_match.group(1))
                pass_count = int(summary_match.group(2))
                comptt = int(summary_match.group(3))
                essential_repeat = int(summary_match.group(4))
                break
            # Fallback regex: broader match for numbers after keywords
            fallback_match = re.search(
                r"(?i)CANDIDATES\s*:?\s*(\d+)\s*.*?PASS\s*:?\s*(\d+)\s*.*?COMPTT\.?\s*:?\s*(\d+)\s*.*?ESSENTIAL\s*REPEAT\s*:?\s*(\d+)",
                line
            )
            if fallback_match:
                total_candidates = int(fallback_match.group(1))
                pass_count = int(fallback_match.group(2))
                comptt = int(fallback_match.group(3))
                essential_repeat = int(fallback_match.group(4))
                break
    
    students = []
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        if re.match(r"^\d{8}\s+[MF]\s+", line):
            match = re.match(r"^(\d{8})\s+([MF])\s+([A-Z\s]+)\s+(.*)$", line)
            if match and (i+1) < len(lines):
                roll, gender, name, subs_raw = match.groups()
                subject_codes = re.findall(r"\d{3}", subs_raw)
                marks_line = lines[i+1].strip()
              # Updated result status logic
                res_status = ""
                possible_res_tokens = {"PASS", "COMP", "ABST", "ESSENTIAL REPEAT", "ESSNTL RPT", "FAIL", "E.R.", "E R", "ER"}
                line_upper = line.upper().strip()

                # Try exact matching of phrases from the possible set
                for token in possible_res_tokens:
                    if token in line_upper:
                        res_status = token
                        break





                tokens = marks_line.split()
                num_pairs = len(tokens) // 2
                marks_list = []
                grades_list = []
                for k in range(num_pairs):
                    mark_token = tokens[2*k]
                    grade_token = tokens[2*k + 1]
                    # Forcefully assign grade as AB if marks are AB
                    mark_value = mark_token if not mark_token.isdigit() else int(mark_token)
                    grade_value = "AB" if str(mark_value).strip().upper() == "AB" else grade_token.strip().upper()
                    marks_list.append(mark_value)
                    grades_list.append(grade_value)

                i += 2
                student = {
                    "Roll Number": roll,
                    "Name": name.strip().title(),
                    "Gender": "Male" if gender == "M" else "Female",
                    "RES": res_status
                }
                valid_subject_codes = []
                for j in range(min(len(subject_codes), len(marks_list))):
                    code = subject_codes[j]
                    subject_name = SUBJECT_MAP.get(code, f"Subject {code}")
                    student[subject_name] = marks_list[j]
                    student[f"{subject_name} Grade"] = grades_list[j]
                    valid_subject_codes.append(code)
                student["Stream"] = detect_stream(valid_subject_codes)
                students.append(student)
            else:
                i += 1
        else:
            i += 1
    return school_name, students, total_candidates, pass_count, comptt, essential_repeat

def calculate_total_and_percentage(df, subject_columns):
    eligible = [subj for subj in subject_columns if SUBJECT_MAX_MARKS.get(subj, 100) == 100]
    def best_five_total(row):
        marks = [safe_int(row[subj]) for subj in eligible]
        marks.sort(reverse=True)
        return sum(marks[:5])
    df["Best Five Total"] = df.apply(best_five_total, axis=1)
    df["Percentage"] = df["Best Five Total"].apply(lambda x: round((x / 500) * 100, 2))
    return df

def new_columns_dict_order(df, base_order):
    ordered_cols = []
    for col in base_order:
        if col in df.columns:
            ordered_cols.append(col)
    subject_cols = [col for col in df.columns if col not in base_order and not col.endswith("Grade")]
    for subj in subject_cols:
        grade_col = subj + " Grade"
        ordered_cols.append(subj)
        if grade_col in df.columns:
            ordered_cols.append(grade_col)
    for col in df.columns:
        if col not in ordered_cols:
            ordered_cols.append(col)
    return ordered_cols

def remove_empty_subject_columns(df, base_keys):
    subject_columns = [col for col in df.columns if col not in base_keys 
                       and col not in ["Total Marks", "Percentage", "Best Five Total"]
                       and not col.endswith("Grade")]
    cols_to_remove = []
    for subj in subject_columns:
        if df[subj].fillna("").astype(str).str.strip().eq("").all():
            cols_to_remove.append(subj)
            grade_col = subj + " Grade"
            if grade_col in df.columns:
                cols_to_remove.append(grade_col)
    return df.drop(columns=cols_to_remove, errors="ignore")

def create_multiindex_df(df, base_order):
    new_columns = []
    for col in base_order:
        if col in df.columns:
            new_columns.append(("", col))
    subject_cols = [col for col in df.columns if col not in base_order and not col.endswith("Grade")]
    for subj in subject_cols:
        grade_col = subj + " Grade"
        if grade_col in df.columns:
            new_columns.append((subj, "Marks"))
            new_columns.append((subj, "Grade"))
        else:
            new_columns.append((subj, ""))
    df_new = df.copy()
    df_new = df_new[new_columns_dict_order(df_new, base_order)]
    df_new.columns = pd.MultiIndex.from_tuples(new_columns)
    return df_new

def get_marks_summary(df, subject):
    marks_series = df[subject].astype(str).str.strip().str.upper()
    marks = pd.to_numeric(marks_series.where(marks_series != "AB"), errors='coerce')

    summary = {}
    ranges = {
        "100": (100, 100),
        "96-99": (96, 99),
        "91-95": (91, 95),
        "86-90": (86, 90),
        "81-85": (81, 85),
        "76-80": (76, 80),
        "71-75": (71, 75),
        "66-70": (66, 70),
        "61-65": (61, 65),
        "Below 60": (0, 59),
        "Below 33": (0, 32)
    }
    ab_count = marks_series.eq("AB").sum()

    for label, (low, high) in ranges.items():
        if label == "Below 33":
            below_33_count = int(marks[(marks >= low) & (marks <= high)].count()) - ab_count
            summary[label] = max(0, below_33_count)
        else:
            summary[label] = int(marks[(marks >= low) & (marks <= high)].count())

    total = int(marks.notna().sum())
    summary["Total"] = total
    average = marks.mean() if total > 0 else 0
    summary["Average"] = round(average, 2)
    return summary

def get_grade_summary(df, subject):
    grade_col = subject + " Grade"
    if grade_col in df.columns:
        grades = df[grade_col].astype(str).str.strip().str.upper()
        grade_counts = grades.value_counts().to_dict()
        custom_order = ["A1", "A2", "B1", "B2", "C1", "C2", "D1", "D2", "E", "AB"]
        sorted_grade_counts = {grade: grade_counts.get(grade, 0) for grade in custom_order}
        return sorted_grade_counts
    else:
        return {}




def get_overall_percentage_summary(df):
    df_filtered = df[df["RES"].str.upper() != "ABST"]
    perc = pd.to_numeric(df_filtered["Percentage"], errors='coerce')
    summary = {}
    ranges = {
        "100": (100, 100),
        "96-99": (96, 99),
        "91-95": (91, 95),
        "86-90": (86, 90),
        "81-85": (81, 85),
        "76-80": (76, 80),
        "71-75": (71, 75),
        "66-70": (66, 70),
        "61-65": (61, 65),
        "Below 60": (0, 59),
        "Below 33": (0, 32)
    }
    for label, (low, high) in ranges.items():
        summary[label] = int(perc[(perc >= low) & (perc <= high)].count())
    total = int(perc.notna().sum())
    summary["Total"] = total
    average = perc.mean() if total > 0 else 0
    summary["Average"] = round(average, 2)
    return summary

# -------------------------------
# PPT Generation Helper Functions
# -------------------------------
def generate_pie_chart_image(data_dict, title, figsize=(4, 3)):
    """
    Generate a pie chart image from numeric data and return it as BytesIO.
    """
    labels = [k for k, v in data_dict.items() if v > 0]
    values = [v for v in data_dict.values() if v > 0]
    
    if not values:
        return None  # Return None if no data to avoid blank charts

    fig, ax = plt.subplots(figsize=figsize)
    wedges, texts, autotexts = ax.pie(
        values,
        labels=labels,
        autopct='%1.1f%%',
        startangle=90,
        colors=PIE_COLORS[:len(values)],
        textprops={'fontsize': 8, 'color': 'black'},
        wedgeprops={'edgecolor': 'white', 'linewidth': 1}
    )
    ax.set_title(title, fontsize=10, fontweight='bold', pad=15)
    ax.axis('equal')
    
    for text in texts:
        text.set_fontsize(8)
        text.set_color('black')
    for autotext in autotexts:
        autotext.set_fontsize(7)
        autotext.set_color('white')
        autotext.set_weight('bold')
    
    fig.tight_layout()
    img_stream = io.BytesIO()
    fig.savefig(img_stream, format='png', bbox_inches='tight', dpi=150)
    plt.close(fig)
    img_stream.seek(0)
    return img_stream

def add_summary_table(slide, data_dict, left, top, width, height, title_text):
    """
    Add a table to a slide displaying summary data (two columns: Metric and Value).
    Includes 'Total' in the table.
    """
    filtered = {k: (0 if pd.isna(v) else v) for k, v in data_dict.items() if k != "Average"}
    rows = len(filtered) + 1
    cols = 2
    table_shape = slide.shapes.add_table(rows, cols, left, top, width, height)
    table = table_shape.table
    table.cell(0, 0).text = "Metric"
    table.cell(0, 1).text = "Value"
    for col in range(2):
        cell = table.cell(0, col)
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor(0, 102, 204)
        for paragraph in cell.text_frame.paragraphs:
            paragraph.font.bold = True
            paragraph.font.size = Pt(12)
            paragraph.font.color.rgb = RGBColor(255, 255, 255)
    row_idx = 1
    for k, v in filtered.items():
        table.cell(row_idx, 0).text = str(k)
        table.cell(row_idx, 1).text = str(v)
        for paragraph in table.cell(row_idx, 0).text_frame.paragraphs:
            paragraph.font.size = Pt(10)
        for paragraph in table.cell(row_idx, 1).text_frame.paragraphs:
            paragraph.font.size = Pt(10)
        row_idx += 1

def add_stream_table(slide, df, stream, left, top, width, height, header_color):
    """
    Add a table for top performers of a specific stream.
    """
    df = df.reset_index(drop=True)
    columns = ['Rank', 'Name', 'Total', 'Percentage']
    rows = max(len(df) + 1, 2)
    table_shape = slide.shapes.add_table(rows, len(columns), left, top, width, height)
    table = table_shape.table

    for col_idx, col_name in enumerate(columns):
        cell = table.cell(0, col_idx)
        cell.text = col_name
        cell.fill.solid()
        cell.fill.fore_color.rgb = header_color
        for paragraph in cell.text_frame.paragraphs:
            paragraph.font.bold = True
            paragraph.font.size = Pt(10)
            paragraph.font.color.rgb = RGBColor(255, 255, 255)
            paragraph.alignment = PP_ALIGN.CENTER

    if df.empty:
        cell = table.cell(1, 0)
        cell.text = "No top performers available"
        cell.merge(table.cell(1, len(columns) - 1))
        for paragraph in cell.text_frame.paragraphs:
            paragraph.font.size = Pt(9)
            paragraph.alignment = PP_ALIGN.CENTER
        return

    for row_idx, row in df.iterrows():
        table.cell(row_idx + 1, 0).text = str(row['Rank'])
        table.cell(row_idx + 1, 1).text = row['Name']
        table.cell(row_idx + 1, 2).text = str(row['Best Five Total'])
        table.cell(row_idx + 1, 3).text = f"{row['Percentage']}%"
        for col_idx in range(len(columns)):
            for paragraph in table.cell(row_idx + 1, col_idx).text_frame.paragraphs:
                paragraph.font.size = Pt(9)
                paragraph.alignment = PP_ALIGN.CENTER

def add_master_layout(slide, school_name, session, slide_number, total_slides, show_cards=False, summary_dict=None):
    """
    Add a master layout with top bar, session button, bottom bar with slide number, and optional metric cards.
    """
    top_bar = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(0.8))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = COLOR_SCHEME["top_bar"]
    
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(0.1), Inches(9), Inches(0.6))
    tf = txBox.text_frame
    tf.text = school_name
    p = tf.paragraphs[0]
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = COLOR_SCHEME["text"]
    p.alignment = PP_ALIGN.LEFT

    button = slide.shapes.add_shape(1, Inches(8.5), Inches(0.15), Inches(1.2), Inches(0.5))
    button.fill.solid()
    button.fill.fore_color.rgb = COLOR_SCHEME["button"]
    button.line.color.rgb = RGBColor(0, 0, 0)
    
    txBox = slide.shapes.add_textbox(Inches(8.5), Inches(0.15), Inches(1.2), Inches(0.5))
    tf = txBox.text_frame
    tf.text = session
    p = tf.paragraphs[0]
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = COLOR_SCHEME["text"]
    p.alignment = PP_ALIGN.CENTER
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    bottom_bar = slide.shapes.add_shape(1, Inches(0), Inches(7.0), Inches(10), Inches(0.5))
    bottom_bar.fill.solid()
    bottom_bar.fill.fore_color.rgb = COLOR_SCHEME["bottom_bar"]
    
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(7.0), Inches(2), Inches(0.5))
    tf = txBox.text_frame
    tf.text = f"Slide {slide_number} of {total_slides}"
    p = tf.paragraphs[0]
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = COLOR_SCHEME["text"]
    p.alignment = PP_ALIGN.LEFT
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    txBox = slide.shapes.add_textbox(Inches(8.0), Inches(7.0), Inches(1.5), Inches(0.5))
    tf = txBox.text_frame
    tf.text = session
    p = tf.paragraphs[0]
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = COLOR_SCHEME["text"]
    p.alignment = PP_ALIGN.RIGHT
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    if show_cards and summary_dict is not None:
        average = summary_dict.get("Average", 0)
        above_90 = sum([summary_dict.get("100", 0), summary_dict.get("96-99", 0), summary_dict.get("91-95", 0)])
        between_80_90 = sum([summary_dict.get("86-90", 0), summary_dict.get("81-85", 0)])
        between_70_80 = sum([summary_dict.get("76-80", 0), summary_dict.get("71-75", 0)])
        between_60_70 = sum([summary_dict.get("66-70", 0), summary_dict.get("61-65", 0)])
        below_60 = summary_dict.get("Below 60", 0)
        below_33 = summary_dict.get("Below 33", 0)

        card_width = Inches(1.5)
        card_height = Inches(0.8)
        start_x = Inches(0.5)
        spacing = Inches(0.2)
        y_position = Inches(1.0)

        card1 = slide.shapes.add_shape(1, start_x, y_position, card_width, card_height)
        card1.fill.solid()
        card1.fill.fore_color.rgb = COLOR_SCHEME["card1"]
        txBox = slide.shapes.add_textbox(start_x, y_position, card_width, card_height)
        tf = txBox.text_frame
        tf.text = f"Average\n{average:.2f}%"
        for p in tf.paragraphs:
            p.font.size = Pt(10)
            p.font.bold = True
            p.font.color.rgb = COLOR_SCHEME["text"]
            p.alignment = PP_ALIGN.CENTER
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE

        card2 = slide.shapes.add_shape(1, start_x + card_width + spacing, y_position, card_width, card_height)
        card2.fill.solid()
        card2.fill.fore_color.rgb = COLOR_SCHEME["card2"]
        txBox = slide.shapes.add_textbox(start_x + card_width + spacing, y_position, card_width, card_height)
        tf = txBox.text_frame
        tf.text = f">90%\n{above_90}"
        for p in tf.paragraphs:
            p.font.size = Pt(10)
            p.font.bold = True
            p.font.color.rgb = COLOR_SCHEME["text"]
            p.alignment = PP_ALIGN.CENTER
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE

        card3 = slide.shapes.add_shape(1, start_x + 2*(card_width + spacing), y_position, card_width, card_height)
        card3.fill.solid()
        card3.fill.fore_color.rgb = COLOR_SCHEME["card3"]
        txBox = slide.shapes.add_textbox(start_x + 2*(card_width + spacing), y_position, card_width, card_height)
        tf = txBox.text_frame
        tf.text = f"80-90%\n{between_80_90}"
        for p in tf.paragraphs:
            p.font.size = Pt(10)
            p.font.bold = True
            p.font.color.rgb = COLOR_SCHEME["text"]
            p.alignment = PP_ALIGN.CENTER
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE

        card4 = slide.shapes.add_shape(1, start_x + 3*(card_width + spacing), y_position, card_width, card_height)
        cardswagen = slide.shapes.add_shape(1, start_x + 3*(card_width + spacing), y_position, card_width, card_height)
        card4.fill.solid()
        card4.fill.fore_color.rgb = COLOR_SCHEME["card4"]
        txBox = slide.shapes.add_textbox(start_x + 3*(card_width + spacing), y_position, card_width, card_height)
        tf = txBox.text_frame
        tf.text = f"70-80%\n{between_70_80}"
        for p in tf.paragraphs:
            p.font.size = Pt(10)
            p.font.bold = True
            p.font.color.rgb = COLOR_SCHEME["text"]
            p.alignment = PP_ALIGN.CENTER
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE

        card5 = slide.shapes.add_shape(1, start_x + 4*(card_width + spacing), y_position, card_width, card_height)
        card5.fill.solid()
        card5.fill.fore_color.rgb = COLOR_SCHEME["card5"]
        txBox = slide.shapes.add_textbox(start_x + 4*(card_width + spacing), y_position, card_width, card_height)
        tf = txBox.text_frame
        tf.text = f"60-70%\n{between_60_70}"
        for p in tf.paragraphs:
            p.font.size = Pt(10)
            p.font.bold = True
            p.font.color.rgb = COLOR_SCHEME["text"]
            p.alignment = PP_ALIGN.CENTER
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE

        card6 = slide.shapes.add_shape(1, start_x + 5*(card_width + spacing), y_position, card_width, card_height)
        card6.fill.solid()
        card6.fill.fore_color.rgb = COLOR_SCHEME["card6"]
        txBox = slide.shapes.add_textbox(start_x + 5*(card_width + spacing), y_position, card_width, card_height)
        tf = txBox.text_frame
        tf.text = f"<60%: {below_60}\n<33%: {below_33}"
        for p in tf.paragraphs:
            p.font.size = Pt(9)
            p.font.bold = True
            p.font.color.rgb = COLOR_SCHEME["text"]
            p.alignment = PP_ALIGN.CENTER
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE

# -------------------------------
# PPT Generation Helper Functions
# -------------------------------
def add_master_layout(slide, school_name, session, slide_number, total_slides, show_cards=False, summary_dict=None):
    """
    Add a master layout with top bar, session button, and bottom bar with slide number.
    Metric cards are removed as per request.
    """
    top_bar = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(0.8))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = COLOR_SCHEME["top_bar"]
    
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(0.1), Inches(9), Inches(0.6))
    tf = txBox.text_frame
    tf.text = school_name
    p = tf.paragraphs[0]
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = COLOR_SCHEME["text"]
    p.alignment = PP_ALIGN.LEFT

    button = slide.shapes.add_shape(1, Inches(8.5), Inches(0.15), Inches(1.2), Inches(0.5))
    button.fill.solid()
    button.fill.fore_color.rgb = COLOR_SCHEME["button"]
    button.line.color.rgb = RGBColor(0, 0, 0)
    
    txBox = slide.shapes.add_textbox(Inches(8.5), Inches(0.15), Inches(1.2), Inches(0.5))
    tf = txBox.text_frame
    tf.text = session
    p = tf.paragraphs[0]
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = COLOR_SCHEME["text"]
    p.alignment = PP_ALIGN.CENTER
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    bottom_bar = slide.shapes.add_shape(1, Inches(0), Inches(7.0), Inches(10), Inches(0.5))
    bottom_bar.fill.solid()
    bottom_bar.fill.fore_color.rgb = COLOR_SCHEME["bottom_bar"]
    
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(7.0), Inches(2), Inches(0.5))
    tf = txBox.text_frame
    tf.text = f"Slide {slide_number} of {total_slides}"
    p = tf.paragraphs[0]
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = COLOR_SCHEME["text"]
    p.alignment = PP_ALIGN.LEFT
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    txBox = slide.shapes.add_textbox(Inches(8.0), Inches(7.0), Inches(1.5), Inches(0.5))
    tf = txBox.text_frame
    tf.text = session
    p = tf.paragraphs[0]
    p.font.size = Pt(12)
    p.font.bold = True
    p.font.color.rgb = COLOR_SCHEME["text"]
    p.alignment = PP_ALIGN.RIGHT
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE

def add_summary_table(slide, data_dict, left, top, width, height, title_text):
    """
    Add a table to a slide displaying summary data (two columns: Metric and Value).
    Includes all groupings, 'Total', and 'Average' below 'Total'.
    """
    # Prepare data: include all metrics except Average initially, then add Total and Average
    filtered = {k: (0 if pd.isna(v) else v) for k, v in data_dict.items() if k != "Average"}
    # Ensure 'Total' exists, even if zero
    if 'Total' not in filtered:
        filtered['Total'] = 0
    # Add Average if it exists
    if 'Average' in data_dict:
        filtered['Average'] = 0 if pd.isna(data_dict['Average']) else round(data_dict['Average'], 2)
    
    # Order: groupings first, then Total, then Average
    ordered_keys = [k for k in filtered.keys() if k not in ['Total', 'Average']]
    ordered_keys.append('Total')
    if 'Average' in filtered:
        ordered_keys.append('Average')
    
    rows = len(ordered_keys) + 1  # Header row + data rows
    cols = 2
    table_shape = slide.shapes.add_table(rows, cols, left, top, width, height)
    table = table_shape.table
    table.cell(0, 0).text = "Metric"
    table.cell(0, 1).text = "Value"
    for col in range(2):
        cell = table.cell(0, col)
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor(0, 102, 204)
        for paragraph in cell.text_frame.paragraphs:
            paragraph.font.bold = True
            paragraph.font.size = Pt(12)
            paragraph.font.color.rgb = RGBColor(255, 255, 255)
    
    row_idx = 1
    for k in ordered_keys:
        table.cell(row_idx, 0).text = str(k)
        table.cell(row_idx, 1).text = str(filtered[k])
        for paragraph in table.cell(row_idx, 0).text_frame.paragraphs:
            paragraph.font.size = Pt(10)
        for paragraph in table.cell(row_idx, 1).text_frame.paragraphs:
            paragraph.font.size = Pt(10)
        row_idx += 1

def generate_detailed_report_ppt(school_name, stream_label, session, full_df, top_performers_df,
                                 marks_summary, grade_summary, overall_summary, subject_summaries):
    """
    Generate a detailed PPT for stream-wise reports with:
      Slide 1: Title
      Slides 2–5: Top Performers by Stream (one slide per non-empty stream: Medical, Non-Medical, Commerce, Arts)
      Slides 6+: Stream-wise Marks Distribution (one slide per non-empty stream)
      Slides N+: Subject-wise Marks Distribution (one slide per subject)
      Slides M+: Subject-wise Grade Distribution (one slide per subject)
    All slides use master layout without cards. Tables include all groupings, Total, and Average.
    """
    prs = Presentation()
    streams = ['Medical', 'Non-Medical', 'Commerce', 'Arts']  # Exclude 'Unknown' to avoid unnecessary slides
    stream_configs = [
        {'name': 'Medical', 'header_color': COLOR_SCHEME['table_header_medical']},
        {'name': 'Non-Medical', 'header_color': COLOR_SCHEME['table_header_non_medical']},
        {'name': 'Commerce', 'header_color': COLOR_SCHEME['table_header_commerce']},
        {'name': 'Arts', 'header_color': COLOR_SCHEME['table_header_arts']},
    ]

    # Filter non-empty streams and subjects
    valid_streams = [s for s in streams if not full_df[full_df['Stream'] == s].empty]
    valid_subjects = [subj for subj, sums in subject_summaries.items() if sums.get('marks', {}).get('Total', 0) > 0]
    
    # Calculate total slides: 1 (title) + len(valid_streams) (top performers) + len(valid_streams) (stream marks) + 
    # len(valid_subjects) (subject marks) + len(valid_subjects) (subject grades)
    total_slides = 1 + len(valid_streams) + len(valid_streams) + len(valid_subjects) + len(valid_subjects)

    # Slide 1: Title Slide
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    add_master_layout(slide, school_name, session, slide_number=1, total_slides=total_slides)
    slide.shapes.title.text = f"CBSE {stream_label} Results"
    subtitle = slide.placeholders[1]
    subtitle.text = "Stream-wise Performance Analysis"
    slide.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 102, 204)
    subtitle.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 102, 204)
    slide.shapes.title.top = Inches(1.5)

    # Slides 2+: Top Performers by Stream
    slide_number = 2
    for config in stream_configs:
        stream = config['name']
        if stream not in valid_streams:
            continue  # Skip empty streams
        header_color = config['header_color']
        stream_df = full_df[full_df['Stream'] == stream].copy()
        
        if not stream_df.empty:
            stream_df['Rank'] = stream_df['Best Five Total'].rank(method='min', ascending=False).astype(int)
            top_stream_df = stream_df.sort_values(['Rank', 'Best Five Total'], ascending=[True, False])\
                                    .query("Rank <= 3")[['Rank', 'Name', 'Best Five Total', 'Percentage']]
        else:
            top_stream_df = stream_df

        slide = prs.slides.add_slide(prs.slide_layouts[5])
        add_master_layout(slide, school_name, session, slide_number=slide_number, total_slides=total_slides)
        tx = slide.shapes.add_textbox(Inches(0.5), TOP_MARGIN + Inches(0.8), Inches(9), Inches(0.5))
        tf = tx.text_frame
        tf.text = f"🏆 {stream} Top Performers"
        p = tf.paragraphs[0]
        p.font.size = Pt(24)
        p.font.bold = True
        p.font.color.rgb = COLOR_SCHEME["top_bar"]

        add_stream_table(slide, top_stream_df, stream, Inches(1), TOP_MARGIN + Inches(1.8),
                         Inches(8), Inches(2), header_color)
        slide_number += 1

    # Slides N+: Stream-wise Marks Distribution
    for stream in valid_streams:
        stream_df = full_df[full_df['Stream'] == stream].copy()
        if stream_df.empty:
            continue
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        add_master_layout(slide, school_name, session, slide_number=slide_number, total_slides=total_slides)
        txBox = slide.shapes.add_textbox(Inches(0.5), TOP_MARGIN + Inches(0.8), Inches(9), Inches(0.5))
        tf = txBox.text_frame
        tf.text = f"{stream} Marks Distribution"
        tf.paragraphs[0].font.size = Pt(24)
        tf.paragraphs[0].font.bold = True
        tf.paragraphs[0].font.color.rgb = RGBColor(0, 102, 204)

        stream_marks_summary = get_overall_percentage_summary(stream_df)
        add_summary_table(slide, stream_marks_summary, Inches(0.5), TOP_MARGIN + Inches(1.5), Inches(4.5), Inches(3),
                         f"{stream} Marks Summary")
        chart_data = {k: v for k, v in stream_marks_summary.items() if k not in ["Total", "Average"] and isinstance(v, (int, float))}
        chart_img = generate_pie_chart_image(chart_data, f"{stream} Marks Distribution", figsize=(4, 3))
        if chart_img:
            slide.shapes.add_picture(chart_img, Inches(5.2), TOP_MARGIN + Inches(1.5), width=Inches(4), height=Inches(3))
        slide_number += 1

    # Slides M+: Subject-wise Marks Distribution
    for subject in valid_subjects:
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        add_master_layout(slide, school_name, session, slide_number=slide_number, total_slides=total_slides)
        txBox = slide.shapes.add_textbox(Inches(0.5), TOP_MARGIN + Inches(0.8), Inches(9), Inches(0.5))
        tf = txBox.text_frame
        tf.text = f"{subject} Marks Distribution"
        tf.paragraphs[0].font.size = Pt(24)
        tf.paragraphs[0].font.bold = True
        tf.paragraphs[0].font.color.rgb = RGBColor(0, 102, 204)

        marks_summary = subject_summaries[subject].get("marks", {})
        add_summary_table(slide, marks_summary, Inches(0.5), TOP_MARGIN + Inches(1.5), Inches(4.5), Inches(3),
                         f"{subject} Marks Summary")
        chart_data = {k: v for k, v in marks_summary.items() if k not in ["Total", "Average"] and isinstance(v, (int, float))}
        chart_img = generate_pie_chart_image(chart_data, f"{subject} Marks Distribution", figsize=(4, 3))
        if chart_img:
            slide.shapes.add_picture(chart_img, Inches(5.2), TOP_MARGIN + Inches(1.5), width=Inches(4), height=Inches(3))
        slide_number += 1

    # Slides O+: Subject-wise Grade Distribution
    for subject in valid_subjects:
        grade_summary = subject_summaries[subject].get("grade", {})
        if not grade_summary:
            continue  # Skip if no grades available
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        add_master_layout(slide, school_name, session, slide_number=slide_number, total_slides=total_slides)
        txBox = slide.shapes.add_textbox(Inches(0.5), TOP_MARGIN + Inches(0.8), Inches(9), Inches(0.5))
        tf = txBox.text_frame
        tf.text = f"{subject} Grade Distribution"
        tf.paragraphs[0].font.size = Pt(24)
        tf.paragraphs[0].font.bold = True
        tf.paragraphs[0].font.color.rgb = RGBColor(0, 102, 204)

        add_summary_table(slide, grade_summary, Inches(0.5), TOP_MARGIN + Inches(1.5), Inches(4.5), Inches(3),
                         f"{subject} Grade Summary")
        chart_data = {k: v for k, v in grade_summary.items() if isinstance(v, (int, float))}
        chart_img = generate_pie_chart_image(chart_data, f"{subject} Grade Distribution", figsize=(4, 3))
        if chart_img:
            slide.shapes.add_picture(chart_img, Inches(5.2), TOP_MARGIN + Inches(1.5), width=Inches(4), height=Inches(3))
        slide_number += 1

    ppt_io = io.BytesIO()
    prs.save(ppt_io)
    ppt_io.seek(0)
    return ppt_io

def generate_subject_report_ppt(school_name, subject, marks_summary, grade_summary, full_df):
    """
    Generate a subject-specific PPT report with:
      Slide 1: Title (Subject Report)
      Slide 2: Marks Grouping Summary (table with all groupings, Total, Average & pie chart)
      Slide 3: Grade Grouping Summary (table with all groupings, Total, Average & pie chart)
      Slides 4+: Grouped Students by Score Ranges (Above 90%, 80–90%, etc.), with max 12 students per slide
    """
    prs = Presentation()
    slides = []  # Track all slides dynamically
    slide_number = 1

    # Slide 1: Title
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slides.append(slide)
    add_master_layout(slide, school_name, "Session: 2025-26", slide_number=slide_number, total_slides=len(slides))
    slide.shapes.title.text = f"Subject Report: {subject}"
    subtitle = slide.placeholders[1]
    subtitle.text = "Marks, Grade, and Score Range Report"
    slide.shapes.title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 102, 204)
    subtitle.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 102, 204)
    slide.shapes.title.top = Inches(1.5)
    slide_number += 1

    # Slide 2: Marks Grouping
    if marks_summary:
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        slides.append(slide)
        add_master_layout(slide, school_name, "Session: 2025-26", slide_number=slide_number, total_slides=len(slides))
        add_summary_table(slide, marks_summary, Inches(0.5), Inches(0.3) + Inches(2.0), Inches(4.5), Inches(3),
                         f"{subject} Marks Grouping")
        marks_chart_data = {k: v for k, v in marks_summary.items() if k not in ["Total", "Average"] and isinstance(v, (int, float)) and v > 0}
        if marks_chart_data:
            marks_chart_img = generate_pie_chart_image(marks_chart_data, "Marks Distribution", figsize=(4, 3))
            if marks_chart_img:
                slide.shapes.add_picture(marks_chart_img, Inches(5.2), Inches(0.3) + Inches(2.0), width=Inches(4), height=Inches(3))
        slide_number += 1

    # Slide 3: Grade Grouping (if grades exist)
    if grade_summary:
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        slides.append(slide)
        add_master_layout(slide, school_name, "Session: 2025-26", slide_number=slide_number, total_slides=len(slides))
        add_summary_table(slide, grade_summary, Inches(0.5), Inches(0.3) + Inches(1.2), Inches(4.5), Inches(3),
                         f"{subject} Grade Grouping")
        grade_chart_data = {k: v for k, v in grade_summary.items() if isinstance(v, (int, float)) and v > 0}
        if grade_chart_data:
            grade_chart_img = generate_pie_chart_image(grade_chart_data, "Grade Distribution", figsize=(4, 3))
            if grade_chart_img:
                slide.shapes.add_picture(grade_chart_img, Inches(5.2), Inches(0.3) + Inches(1.2), width=Inches(4), height=Inches(3))
        slide_number += 1

    # Slides 4+: Grouped Students by Score Ranges
    if full_df is not None and not full_df.empty:
        required_cols = ["Roll Number", "Name", "Stream", subject, subject + " Grade"]
        if all(col in full_df.columns for col in required_cols):
            ranges = [
                ("🏅 Above 90%", lambda df: df[df["Subject_Mark"] >= 90]),
                ("🥈 80–90%", lambda df: df[(df["Subject_Mark"] >= 80) & (df["Subject_Mark"] < 90)]),
                ("🥉 70–80%", lambda df: df[(df["Subject_Mark"] >= 70) & (df["Subject_Mark"] < 80)]),
                ("✅ 60–70%", lambda df: df[(df["Subject_Mark"] >= 60) & (df["Subject_Mark"] < 70)]),
                ("⚠️ Below 60%", lambda df: df[df["Subject_Mark"] < 60]),
                ("🚨 E Grade Students", lambda df: df[df[subject + " Grade"].astype(str).str.upper().str.strip() == "E"]),
                ("🆎 Absent Students", lambda df: df[df[subject].astype(str).str.strip().str.upper() == "AB"])
            ]

            group_df = full_df.copy()
            group_df["Subject_Mark"] = pd.to_numeric(group_df[subject], errors="coerce")

            for title, filter_fn in ranges:
                filtered = filter_fn(group_df)[["Roll Number", "Name", "Stream", subject, subject + " Grade"]].reset_index(drop=True)
                if filtered.empty:
                    continue

                # Split students into chunks of 12
                max_rows_per_slide = 12
                num_students = len(filtered)
                for start_idx in range(0, num_students, max_rows_per_slide):
                    chunk = filtered.iloc[start_idx:start_idx + max_rows_per_slide]
                    if chunk.empty or len(chunk) == 0:
                        continue

                    # Create table with exact number of rows: 1 header + len(chunk)
                    slide = prs.slides.add_slide(prs.slide_layouts[5])
                    slides.append(slide)
                    add_master_layout(slide, school_name, "Session: 2025-26", slide_number=slide_number, total_slides=len(slides))

                    # Add title
                    tx = slide.shapes.add_textbox(Inches(0.5), Inches(0.3) + Inches(0.8), Inches(9), Inches(0.5))
                    tf = tx.text_frame
                    part_suffix = f" (Part {start_idx // max_rows_per_slide + 1})" if num_students > max_rows_per_slide else ""
                    tf.text = f"{title} – {subject}{part_suffix}"
                    tf.paragraphs[0].font.size = Pt(24)
                    tf.paragraphs[0].font.bold = True
                    tf.paragraphs[0].font.color.rgb = RGBColor(0, 102, 204)

                    # Add table
                    table = slide.shapes.add_table(len(chunk) + 1, 5, Inches(0.5), Inches(0.3) + Inches(1.5), Inches(9), Inches(5)).table
                    headers = ["Roll Number", "Name", "Stream", "Marks", "Grade"]
                    for col_idx, h in enumerate(headers):
                        cell = table.cell(0, col_idx)
                        cell.text = h
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = RGBColor(0, 102, 204)
                        for p in cell.text_frame.paragraphs:
                            p.font.color.rgb = RGBColor(255, 255, 255)
                            p.font.bold = True
                            p.font.size = Pt(12)

                    # Populate table rows
                    for row_idx, (_, row) in enumerate(chunk.iterrows()):
                        table.cell(row_idx + 1, 0).text = str(row["Roll Number"])
                        table.cell(row_idx + 1, 1).text = str(row["Name"])
                        table.cell(row_idx + 1, 2).text = str(row["Stream"])
                        table.cell(row_idx + 1, 3).text = str(row[subject])
                        table.cell(row_idx + 1, 4).text = str(row[subject + " Grade"])
                        for col in range(5):
                            for p in table.cell(row_idx + 1, col).text_frame.paragraphs:
                                p.font.size = Pt(10)

                    slide_number += 1

    # Update slide numbers with final total
    total_slides = len(slides)
    for i, slide in enumerate(slides, 1):
        add_master_layout(slide, school_name, "Session: 2025-26", slide_number=i, total_slides=total_slides)

    ppt_io = io.BytesIO()
    prs.save(ppt_io)
    ppt_io.seek(0)
    return ppt_io
    
# -------------------------------
# Main Application Logic
# -------------------------------
uploaded_file = st.file_uploader("📤 Upload CBSE Result .TXT File", type="txt")
if uploaded_file:
    try:
        content = uploaded_file.read().decode("utf-8", errors="ignore")
        school_name, students, total_candidates, pass_count, comptt, essential_repeat = parse_cbse_file(content)

        # Extract stream for file naming
        stream_list = [s.get("Stream") for s in students if "Stream" in s]
        stream_name = stream_list[0] if stream_list else "Unknown"

        # Save the uploaded file
        save_uploaded_file(uploaded_file, stream=stream_name, school_name=school_name)

    except Exception as e:
        st.error(f"Error processing file: {e}")
        school_name, students, total_candidates, pass_count, comptt, essential_repeat = "Unknown School", [], 0, 0, 0, 0
    
    st.subheader(f"🏫 School: {school_name}")
    
    if not students:
        st.error("No student records found. Please check the file format.")
    else:
        df = pd.DataFrame(students)
        base_order = ["Roll Number", "Name", "Stream", "Gender", "RES", "Best Five Total", "Percentage"]
        subject_mark_cols = [col for col in df.columns if col not in base_order and not col.endswith("Grade")]
        df_marks = df.copy()
        df_marks = calculate_total_and_percentage(df_marks, subject_mark_cols)
        st.success(f"✅ Parsed successfully. Total students: {len(df_marks)}")
        
        view_option = st.sidebar.radio(
            "Select Dashboard View",
            options=["Stream-wise", "Subject-wise", "📊 Full Graphic View", "🎉 Celebration Poster Generator"]
        )

        # -------------------------------
        # Stream-wise View
        # -------------------------------
        if view_option == "Stream-wise":
            st.markdown("### Overall Summary")
            total_students = len(df_marks)
            absent_count = df_marks.apply(lambda row: any(str(row[col]).strip().upper() == "AB" for col in subject_mark_cols), axis=1).sum()
            boys = df_marks[df_marks["Gender"] == "Male"].shape[0]
            girls = df_marks[df_marks["Gender"] == "Female"].shape[0]
            max_total = df_marks["Best Five Total"].max()
            lowest_total = df_marks["Best Five Total"].min()
            above_90_overall = (df_marks["Percentage"] >= 90).sum()
            below_60_overall = (df_marks["Percentage"] < 60).sum()
            
            summary_cols = st.columns(8)
            summary_cols[0].metric("Total Students", total_students)
            summary_cols[1].metric("Absent", absent_count)
            summary_cols[2].metric("Boys", boys)
            summary_cols[3].metric("Girls", girls)
            summary_cols[4].metric("Max Total", max_total)
            summary_cols[5].metric("Lowest Total", lowest_total)
            summary_cols[6].metric("Above 90%", above_90_overall)
            summary_cols[7].metric("Below 60%", below_60_overall)
            
            streams = {
                "All": df_marks,
                "Medical": df_marks[df_marks["Stream"] == "Medical"],
                "Non-Medical": df_marks[df_marks["Stream"] == "Non-Medical"],
                "Commerce": df_marks[df_marks["Stream"] == "Commerce"],
                "Arts": df_marks[df_marks["Stream"] == "Arts"],
                "Unknown": df_marks[df_marks["Stream"] == "Unknown"]
            }
            
            tab_labels = list(streams.keys())
            tabs = st.tabs(tab_labels)
            for idx, label in enumerate(tab_labels):
                with tabs[idx]:
                    st.subheader(f"Results for {label} Stream")
                    df_tab = streams[label].copy()
                    df_tab = df_tab[new_columns_dict_order(df_tab, base_order)]
                    df_tab = remove_empty_subject_columns(df_tab, set(base_order))
                    df_multi = create_multiindex_df(df_tab, base_order)
                    st.dataframe(df_multi, use_container_width=True)
                    
                    if not df_tab.empty:
                        ranking_df = df_tab.copy()
                        ranking_df["Rank"] = ranking_df["Best Five Total"].rank(method="min", ascending=False).astype(int)
                        ranking_df = ranking_df.sort_values(by=["Rank", "Best Five Total"], ascending=[True, False])
                        top_performers = ranking_df[ranking_df["Rank"] <= 3]
                        st.markdown("**🏆 Top Performers:**")
                        top_base_order = ["Rank", "Roll Number", "Name", "Stream", "Gender", "Best Five Total", "Percentage"]
                        available_columns = [col for col in top_base_order if col in top_performers.columns]
                        st.dataframe(top_performers[available_columns], use_container_width=True)
                    
                    st.markdown("**📊 Subject Wise Marks Summary:**")
                    marks_summary_rows = []
                    subject_list = [col for col in df_tab.columns if col not in base_order and not col.endswith("Grade")]
                    for subject in subject_list:
                        summary = get_marks_summary(df_tab, subject)
                        summary["Subject"] = subject
                        marks_summary_rows.append(summary)
                    if marks_summary_rows:
                        order = ["Subject", "100", "96-99", "91-95", "86-90", "81-85",
                                 "76-80", "71-75", "66-70", "61-65", "Below 60", "Below 33", "Total", "Average"]
                        marks_summary_df = pd.DataFrame(marks_summary_rows)[order]
                        st.dataframe(marks_summary_df, use_container_width=True)
                    else:
                        st.info("No subject marks data available for summary.")
                    
                    st.markdown("**📊 Grade Summary:**")
                    grade_keys = set()
                    for subject in subject_list:
                        grade_summary_dict = get_grade_summary(df_tab, subject)
                        grade_keys.update(grade_summary_dict.keys())
                    grade_keys = sorted(list(grade_keys))
                    
                    grade_summary_rows = []
                    for subject in subject_list:
                        row = {"Subject": subject}
                        grade_summary_dict = get_grade_summary(df_tab, subject)
                        for g in grade_keys:
                            row[g] = grade_summary_dict.get(g, 0)
                        grade_summary_rows.append(row)
                    if grade_summary_rows:
                        grade_summary_df = pd.DataFrame(grade_summary_rows)[["Subject"] + grade_keys]
                        st.dataframe(grade_summary_df, use_container_width=True)
                    else:
                        st.info("No subject grade data available for summary.")
                    
                    st.markdown("**📊 Overall Percentage Summary:**")
                    overall_summary_df = pd.DataFrame([get_overall_percentage_summary(df_tab)])
                    st.dataframe(overall_summary_df, use_container_width=True)
                    
                    # Excel and CSV Download Buttons
                    excel_data = generate_excel(
                        df_tab,
                        sheet_name=label,
                        school_name=school_name,
                        stream=f"{label} Stream",
                        session="Session: 2025-26"
                    )
                    st.download_button(
                        f"Download {label} Excel",
                        excel_data,
                        file_name=f"CBSE_{label}_Results.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
                    csv_data = df_tab.to_csv(index=False).encode("utf-8")
                    st.download_button(
                        f"Download {label} CSV",
                        csv_data,
                        file_name=f"CBSE_{label}_Results.csv",
                        mime="text/csv"
                    )
                    
                    # Detailed PPT Download Button for stream-wise report
                    subject_summaries = {}
                    for subj in subject_list:
                        subject_summaries[subj] = {
                            "marks": get_marks_summary(df_tab, subj),
                            "grade": get_grade_summary(df_tab, subj)
                        }
                    
                    overall_sum = get_overall_percentage_summary(df_tab)
                    
                    ppt_io = generate_detailed_report_ppt(
                        school_name=school_name,
                        stream_label=label,
                        session="Session: 2025-26",
                        full_df=df_tab,
                        top_performers_df=top_performers,
                        marks_summary=marks_summary_df.iloc[0].to_dict() if not marks_summary_df.empty else {},
                        grade_summary=grade_summary_df.iloc[0].to_dict() if not grade_summary_df.empty else {},
                        overall_summary=overall_sum,
                        subject_summaries=subject_summaries
                    )
                    st.download_button(
                        f"Download {label} Detailed PPT Report",
                        ppt_io,
                        file_name=f"CBSE_{label}_Detailed_Report.pptx",
                        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                    )
        
        # -------------------------------
        # Subject-wise View
        # -------------------------------
        elif view_option == "Subject-wise":
            st.header("Subject-wise Information")
            all_subjects = [col for col in df.columns if col not in base_order and not col.endswith("Grade")]
            subject_options = [sub for sub in all_subjects if not df[sub].fillna("").astype(str).str.strip().eq("").all()]
            if subject_options:
                selected_subject = st.selectbox("Select Subject", subject_options)
                subject_df = df[df[selected_subject].fillna("").astype(str).str.strip() != ""].copy()
                
                st.markdown("#### Associate Metrics")
                total_students = len(subject_df)
                absent_count = subject_df[selected_subject].astype(str).str.strip().str.upper().eq("AB").sum()
                above_90 = (pd.to_numeric(subject_df[selected_subject], errors='coerce') >= 90).sum()
                between_80_90 = ((pd.to_numeric(subject_df[selected_subject], errors='coerce') >= 80) & 
                                 (pd.to_numeric(subject_df[selected_subject], errors='coerce') < 90)).sum()
                between_70_80 = ((pd.to_numeric(subject_df[selected_subject], errors='coerce') >= 70) & 
                                 (pd.to_numeric(subject_df[selected_subject], errors='coerce') < 80)).sum()
                between_60_70 = ((pd.to_numeric(subject_df[selected_subject], errors='coerce') >= 60) & 
                                 (pd.to_numeric(subject_df[selected_subject], errors='coerce') < 70)).sum()
                below_60 = (pd.to_numeric(subject_df[selected_subject], errors='coerce') < 60).sum()
                below_33 = (pd.to_numeric(subject_df[selected_subject], errors='coerce') < 33).sum()
                
                summary_cols = st.columns(8)
                summary_cols[0].metric("Total Students", total_students)
                summary_cols[1].metric("Absent", absent_count)
                summary_cols[2].metric("Above 90%", above_90)
                summary_cols[3].metric("80-90%", between_80_90)
                summary_cols[4].metric("70-80%", between_70_80)
                summary_cols[5].metric("60-70%", between_60_70)
                summary_cols[6].metric("Below 60%", below_60)
                summary_cols[7].metric("Below 33%", below_33)
                
                st.markdown("#### Filter by Roll Numbers")
                range_filtered_df = pd.DataFrame()
                custom_filtered_df = pd.DataFrame()
                
                unique_roll_numbers = sorted(subject_df["Roll Number"].unique(), key=lambda x: int(x))
                if unique_roll_numbers:
                    col1, col2 = st.columns(2)
                    with col1:
                        start_choice = st.selectbox("Select Starting Roll Number", unique_roll_numbers + ["Custom"], key="start_choice_range")
                        custom_start = st.text_input("Enter custom Starting Roll Number", key="custom_start_range") if start_choice=="Custom" else start_choice
                    with col2:
                        end_options = unique_roll_numbers + ["Custom"]
                        # default to the last roll number in the list
                        default_end_idx = len(unique_roll_numbers) - 1
                        end_choice = st.selectbox(
                            "Select Ending Roll Number",
                            end_options,
                            index=default_end_idx,
                            key="end_choice_range"
                        )
                        custom_end = (
                            st.text_input("Enter custom Ending Roll Number", key="custom_end_range")
                            if end_choice == "Custom" else end_choice
                        )
                else:
                    st.info("No roll number data available for range filtering.")
                
                st.markdown("#### Enter Additional Roll Numbers (Comma-Separated)")
                custom_rolls_input = st.text_input("Enter roll numbers", key="custom_rolls_union")
                
                if st.button("Filter"):
                    if unique_roll_numbers:
                        try:
                            start_roll_num = int(custom_start)
                            end_roll_num = int(custom_end)
                            subject_df["Roll Number Int"] = subject_df["Roll Number"].astype(int)
                            range_filtered_df = subject_df[(subject_df["Roll Number Int"] >= start_roll_num) & 
                                                           (subject_df["Roll Number Int"] <= end_roll_num)]
                        except Exception as e:
                            st.error("Please enter valid numeric roll numbers for range filtering.")
                    if custom_rolls_input:
                        custom_roll_list = [roll.strip() for roll in custom_rolls_input.split(",") if roll.strip() != ""]
                        if custom_roll_list:
                            custom_filtered_df = subject_df[subject_df["Roll Number"].isin(custom_roll_list)]
                        else:
                            st.error("Please enter at least one valid roll number in the custom field.")
                    
                    if not range_filtered_df.empty or not custom_filtered_df.empty:
                        subject_df_filtered = pd.concat([range_filtered_df, custom_filtered_df]).drop_duplicates(subset="Roll Number")
                    else:
                        subject_df_filtered = subject_df.copy()
                    
                    st.session_state["subject_df_filtered"] = subject_df_filtered
            else:
                st.info("No subject marks information available.")
            
            if "subject_df_filtered" in st.session_state:
                final_df = st.session_state["subject_df_filtered"]
                st.markdown("#### Complete Filtered Listing")
                display_cols = ["Roll Number", "Name", selected_subject]
                subj_grade_col = selected_subject + " Grade"
                if subj_grade_col in final_df.columns:
                    display_cols.append(subj_grade_col)
                st.dataframe(final_df[display_cols].reset_index(drop=True))
                
                final_df["Subject_Mark"] = pd.to_numeric(final_df[selected_subject], errors="coerce")
                top_subject_df = final_df.sort_values("Subject_Mark", ascending=False).head(3)
                st.markdown("**🏆 Top Performers in " + selected_subject + ":**")
                top_disp_cols = ["Roll Number", "Name", selected_subject]
                if subj_grade_col in top_subject_df.columns:
                    top_disp_cols.append(subj_grade_col)
                st.dataframe(top_subject_df[top_disp_cols].reset_index(drop=True))

                # 📌 Categorized Tables Based on Subject Marks
                st.markdown("### 📌 Grouped Students by Score Ranges")

                # Convert subject marks to numeric
                df_filtered = final_df.copy()
                df_filtered["Subject_Mark"] = pd.to_numeric(df_filtered[selected_subject], errors="coerce")

                # Define grouping ranges
                group_definitions = [
                    ("🏅 Above 90%", df_filtered["Subject_Mark"] >= 90),
                    ("🥈 80–90%", (df_filtered["Subject_Mark"] >= 80) & (df_filtered["Subject_Mark"] < 90)),
                    ("🥉 70–80%", (df_filtered["Subject_Mark"] >= 70) & (df_filtered["Subject_Mark"] < 80)),
                    ("✅ 60–70%", (df_filtered["Subject_Mark"] >= 60) & (df_filtered["Subject_Mark"] < 70)),
                    ("⚠️ Below 60%", df_filtered["Subject_Mark"] < 60),
                    ("🚨 E Grade Students", df_filtered[subj_grade_col].astype(str).str.upper().str.strip() == "E")
                ]

                # Display each category
                for label, condition in group_definitions:
                    category_df = df_filtered[condition][["Roll Number", "Name", "Stream", selected_subject, subj_grade_col]]
                    if not category_df.empty:
                        st.markdown(f"**{label}**")
                        st.dataframe(category_df.reset_index(drop=True), use_container_width=True)

                                
                marks_summary = get_marks_summary(final_df, selected_subject)
                grade_summary = get_grade_summary(final_df, selected_subject)
                st.markdown("### Subject Summary Stats")
                st.table(pd.DataFrame([marks_summary]))
                st.markdown("### Grade Summary")
                st.table(pd.DataFrame([grade_summary]))
                
              
                
                excel_data_subject = generate_excel(
                    final_df[display_cols],
                    sheet_name=selected_subject,
                    school_name=school_name,
                    stream=f"Subject-wise: {selected_subject}",
                    session="Session: 2025-26"
                )
                st.download_button(
                    f"Download {selected_subject} Excel",
                    excel_data_subject,
                    file_name=f"CBSE_{selected_subject}_Results.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                csv_data_subject = final_df[display_cols].to_csv(index=False).encode("utf-8")
                st.download_button(
                    f"Download {selected_subject} CSV",
                    csv_data_subject,
                    file_name=f"CBSE_{selected_subject}_Results.csv",
                    mime="text/csv"
                )
                subj_chart_img = generate_pie_chart_image(
                    {k: v for k, v in get_marks_summary(final_df, selected_subject).items() if k not in ["Total", "Average"]},
                    f"{selected_subject} Pie Chart", 
                    figsize=(4, 3)
                )
                st.download_button(
                    f"Download {selected_subject} Pie Chart",
                    data=subj_chart_img,
                    file_name=f"{selected_subject}_PieChart.png",
                    mime="image/png"
                )
                
                # Subject-specific PPT Report Download Button
                subj_ppt = generate_subject_report_ppt(
                    school_name,
                    selected_subject,
                    get_marks_summary(final_df, selected_subject),
                    get_grade_summary(final_df, selected_subject),
                    final_df
                )
                st.download_button(
                    f"Download {selected_subject} Detailed PPT Report",
                    subj_ppt,
                    file_name=f"CBSE_{selected_subject}_Detailed_Report.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )
        elif view_option == "📊 Full Graphic View":                
            st.title("📊 CBSE XII - Full Graphic View Dashboard")
            st.markdown("---")

           # 📈 Top Metrics (Updated to handle ABST exclusion and show ABST count)
            res_counts = df_marks["RES"].str.upper().value_counts()
            abst_count = res_counts.get("ABST", 0)

            # Exclude ABST from total for pass percentage
            adjusted_total = total_candidates - abst_count
            # pass_count = res_counts.get("PASS", 0)
            comptt = res_counts.get("COMP", 0)
            essential_repeat = res_counts.get("ESSENTIAL REPEAT", 0) + res_counts.get("E.R.", 0)
            pass_count = total_candidates-(comptt+essential_repeat+abst_count)

            pass_percentage = round((pass_count / adjusted_total) * 100, 2) if adjusted_total > 0 else 0.0
            boys = df_marks[df_marks["Gender"] == "Male"].shape[0]
            girls = df_marks[df_marks["Gender"] == "Female"].shape[0]

            kpi1, kpi2, kpi3, kpi4, kpi5, kpi6 = st.columns(6)
            with kpi1:
                st.metric(label="🎓 Total Students (Excl. ABST)", value=adjusted_total)
            with kpi2:
                st.metric(label="✅ Pass Percentage", value=f"{pass_percentage}%")
            with kpi3:
                st.metric(label="👦 Boys vs 👧 Girls", value=f"{boys} | {girls}")
            with kpi4:
                st.metric(label="🔄 Compartment", value=comptt)
            with kpi5:
                st.metric(label="📚 Essential Repeat", value=essential_repeat)
            with kpi6:
                st.metric(label="🚫 Absent (ABST)", value=abst_count)


            st.markdown("---")

            # 📊 Pie Charts - 3 in a Row
            pie_col1, pie_col2, pie_col3 = st.columns(3)

            with pie_col1:
                res_counts = df_marks["RES"].str.upper().value_counts()
                pass_count = res_counts.get("PASS", 0)
                fail_count = res_counts.get("FAIL", 0)
                comptt = res_counts.get("COMP", 0)
                essential_repeat = res_counts.get("ESSENTIAL REPEAT", 0) + res_counts.get("E.R.", 0)
                abst_count = res_counts.get("ABST", 0)

               # Reorder to ensure "Absent" (ABST) always comes last
                res_order = [("Pass", pass_count), ("Fail", fail_count), ("Compartment", comptt),
                            ("Essential Repeat", essential_repeat), ("Absent", abst_count)]
                # Reorder while keeping "Absent" at the end
                res_order_sorted = [item for item in res_order if item[0] != "Absent"]
                res_order_sorted.append(("Absent", abst_count))
                labels, values = zip(*res_order_sorted)


                fig1 = px.pie(
                    names=labels,
                    values=values,
                    title="📊 Result Distribution",
                    color=labels,
                    color_discrete_map={
                        "Pass": "#00cc66",
                        "Fail": "#ff3300",
                        "Compartment": "#ff9933",
                        "Essential Repeat": "#3399ff"
                    }
                )
                fig1.update_traces(textinfo="percent+label", textfont_size=12)
                fig1.update_layout(
                    title_x=0.5,
                    legend=dict(orientation="h", yanchor="bottom", y=-0.2, xanchor="center", x=0.5)
                )
                st.plotly_chart(fig1, use_container_width=True)

            with pie_col2:
                fig2 = px.pie(
                    names=["Boys", "Girls"],
                    values=[boys, girls],
                    color_discrete_sequence=["#3399ff", "#ff66cc"],
                    title="👦 Boys vs 👧 Girls"
                )
                st.plotly_chart(fig2, use_container_width=True)

            with pie_col3:
                perc = pd.to_numeric(df_marks["Percentage"], errors="coerce")
                fig3 = px.histogram(
                    perc,
                    nbins=10,
                    color_discrete_sequence=["#ffcc00"],
                    title="🎯 Percentage Distribution"
                )
                fig3.update_layout(bargap=0.2)
                st.plotly_chart(fig3, use_container_width=True)

            st.markdown("---")

            # 📚 Subject-wise Average Marks (Boys vs Girls)
            st.subheader("📚 Subject-wise Average Marks (Boys vs Girls)")
            subject_columns = [col for col in df_marks.columns if col not in ["Roll Number", "Name", "Stream", "Gender", "Best Five Total", "Percentage"] and not col.endswith("Grade")]

            boys_df = df_marks[df_marks["Gender"] == "Male"]
            girls_df = df_marks[df_marks["Gender"] == "Female"]

            data = []
            for subject in subject_columns:
                boys_avg = pd.to_numeric(boys_df[subject], errors='coerce').mean()
                girls_avg = pd.to_numeric(girls_df[subject], errors='coerce').mean()
                if not np.isnan(boys_avg) and not np.isnan(girls_avg):
                    data.append({"Subject": subject, "Gender": "Boys", "Average Marks": round(boys_avg, 2)})
                    data.append({"Subject": subject, "Gender": "Girls", "Average Marks": round(girls_avg, 2)})

            if data:
                df_avg = pd.DataFrame(data)
                fig4 = px.bar(
                    df_avg,
                    x="Subject",
                    y="Average Marks",
                    color="Gender",
                    barmode="group",
                    title="Average Marks by Gender",
                    color_discrete_sequence=["#3399ff", "#ff66cc"]
                )
                fig4.update_layout(xaxis_tickangle=-45, height=500)
                st.plotly_chart(fig4, use_container_width=True)
            else:
                st.info("Not enough subject marks data to compare boys vs girls.")

            st.markdown("---")

            # 📚 Subject-wise Average Marks (All Students Combined)
            st.subheader("📚 Subject-wise Average Marks (All Students Combined)")

            combined_data = []
            for subject in subject_columns:
                avg = pd.to_numeric(df_marks[subject], errors='coerce').mean()
                if not np.isnan(avg):
                    combined_data.append({"Subject": subject, "Average Marks": round(avg, 2)})

            if combined_data:
                df_combined_avg = pd.DataFrame(combined_data)
                fig_combined = px.bar(
                    df_combined_avg,
                    x="Subject",
                    y="Average Marks",
                    title="Subject-wise Average Marks",
                    color_discrete_sequence=["#00cc99"],
                    text_auto=True  # 👈 This line adds values on top of bars
                )

                fig_combined.update_layout(xaxis_tickangle=-45, height=500)
                st.plotly_chart(fig_combined, use_container_width=True)
            else:
                st.info("Not enough data available to display average marks.")


            # 🏆 Top 90% Students
            # st.subheader("🏆 Top 90 Students")
            top90_df = df_marks[df_marks["Percentage"] >= 90].sort_values(by="Best Five Total", ascending=False)

            st.subheader("🏆 Students with 90% and Above")
            st.dataframe(
                top90_df[["Roll Number", "Name", "Stream", "Best Five Total", "Percentage"]].reset_index(drop=True),
                use_container_width=True
            )

            # 🎯 Students Scoring Between 80% and 90%
            st.subheader("🎯 Students Scoring Between 80% and 90%")

            between_80_90_df = df_marks[
                (df_marks["Percentage"] >= 80) & (df_marks["Percentage"] < 90)
            ].sort_values(by="Best Five Total", ascending=False)

            st.dataframe(
                between_80_90_df[["Roll Number", "Name", "Stream", "Best Five Total", "Percentage"]].reset_index(drop=True),
                use_container_width=True
            )

            # 🏅 Subject-wise Toppers
            st.subheader("🏅 Subject-wise Toppers")

            subject_toppers = []

            # Loop through each subject column (excluding grades)
            for subject in subject_columns:
                subject_series = pd.to_numeric(df_marks[subject], errors='coerce')
                max_mark = subject_series.max()
                
                if not np.isnan(max_mark):
                    toppers = df_marks[df_marks[subject] == max_mark][["Roll Number", "Name", "Stream", subject]]
                    for _, row in toppers.iterrows():
                        subject_toppers.append({
                            "Subject": subject,
                            "Roll Number": row["Roll Number"],
                            "Name": row["Name"],
                            "Stream": row["Stream"],
                            "Marks": row[subject]
                        })

            # Convert to DataFrame
            df_subject_toppers = pd.DataFrame(subject_toppers)

            if not df_subject_toppers.empty:
                st.dataframe(df_subject_toppers.reset_index(drop=True), use_container_width=True)
            else:
                st.info("No subject topper data available.")

        
            # 📌 Students with Grade 'E' in any subject – Full Subject Marks
            with st.expander("⚠️ Students with Grade E in Any Subject (Remedial Action Suggested)"):
                # Base columns to exclude
                base_cols = ["Roll Number", "Name", "Gender", "Stream", "RES", "Percentage", "Best Five Total"]

                # Grade columns
                grade_cols = [col for col in df_marks.columns if col.endswith("Grade")]

                # Identify students with at least one grade 'E'
                e_grade_students = df_marks[df_marks[grade_cols].apply(lambda row: 'E' in row.astype(str).str.upper().values, axis=1)]

                if e_grade_students.empty:
                    st.success("✅ No students received Grade E in any subject.")
                else:
                    st.warning(f"🚨 {len(e_grade_students)} students received Grade E. Remedial support is suggested.")

                    # Identify subject columns actually attempted (non-empty marks) for these students
                    attempted_subjects = []
                    for subj in df_marks.columns:
                        if subj not in base_cols and not subj.endswith("Grade"):
                            values = e_grade_students[subj].astype(str).str.strip().str.upper()
                            if not values.replace("AB", "").replace("NAN", "").eq("").all():
                                attempted_subjects.append(subj)

                    # ✅ Format marks: remove .0 or .000000
                    for subj in attempted_subjects:
                        if subj in e_grade_students.columns:
                            e_grade_students[subj] = e_grade_students[subj].apply(
                                lambda x: f"{int(float(x))}" if str(x).replace('.', '', 1).isdigit() and float(x).is_integer() else x
                            )

                    # Define styling function for E-grade subjects (based on hidden grade col)
                    def highlight_e_grades(row):
                        styles = []
                        for col in row.index:
                            if col in attempted_subjects:
                                grade_col = col + " Grade"
                                grade = str(row.get(grade_col, "")).strip().upper()
                                if grade == "E":
                                    styles.append("background-color: #ffcccc; font-weight: bold; color: red;")
                                else:
                                    styles.append("")
                            else:
                                styles.append("")
                        return styles

                    display_cols = ["Roll Number", "Name", "Stream", "RES"] + attempted_subjects
                    hidden_grade_cols = [subj + " Grade" for subj in attempted_subjects if subj + " Grade" in e_grade_students.columns]

                    styled_df = e_grade_students[display_cols + hidden_grade_cols] \
                        .style.apply(highlight_e_grades, axis=1) \
                        .hide(axis="columns", subset=hidden_grade_cols)

                    st.dataframe(styled_df, use_container_width=True)


            with st.expander("📌 Students Absent in Any Subject (Marked as 'AB')"):
                # Base columns to exclude
                base_cols = ["Roll Number", "Name", "Gender", "Stream", "RES", "Percentage", "Best Five Total"]

                # Subject columns (excluding grades and base columns)
                subject_cols = [
                    col for col in df_marks.columns
                    if col not in base_cols and not col.endswith("Grade")
                ]

                # Filter students who have 'AB' in any subject
                def has_ab(row):
                    for col in subject_cols:
                        val = str(row.get(col, "")).strip().upper()
                        if val == "AB":
                            return True
                    return False

                ab_students = df_marks[df_marks.apply(has_ab, axis=1)]

                if ab_students.empty:
                    st.success("✅ No students marked as absent in any subject.")
                else:
                    st.warning(f"🚨 {len(ab_students)} students marked as 'AB' in one or more subjects.")

                    # Keep only subjects that are actually attempted
                    non_empty_subjects = []
                    for subj in subject_cols:
                        values = ab_students[subj].astype(str).str.strip().str.upper()
                        if not values.replace("AB", "").replace("NAN", "").eq("").all():
                            non_empty_subjects.append(subj)

                    # Highlight AB values
                    def highlight_ab(row):
                        styles = []
                        for col in row.index:
                            if col in non_empty_subjects:
                                val = str(row[col]).strip().upper()
                                if val == "AB":
                                    styles.append("background-color: #e6f7ff; color: #006699; font-weight: bold;")
                                else:
                                    styles.append("")
                            else:
                                styles.append("")
                        return styles

                    display_cols = ["Roll Number", "Name", "Stream", "RES"] + non_empty_subjects
                    styled_df = ab_students[display_cols].style.apply(highlight_ab, axis=1)

                    st.dataframe(styled_df, use_container_width=True)



            st.markdown("---")

            # 📚 Subject-wise Grade Distribution Graphs
            st.subheader("📚 Subject-wise Grade Distribution")
            subject_grade_cols = [col for col in df_marks.columns if col.endswith("Grade")]

            if subject_grade_cols:
                for i in range(0, len(subject_grade_cols), 3):  # Three charts in one row
                    sub_col1, sub_col2, sub_col3 = st.columns(3)
                    
                    grade_order = ["A1", "A2", "B1", "B2", "C1", "C2", "D1", "D2", "E", "AB"]

                    if i < len(subject_grade_cols):
                        with sub_col1:
                            subject = subject_grade_cols[i][:-6]
                            grades = df_marks[subject + " Grade"].dropna().str.upper().str.strip()
                            if not grades.empty:
                                counts = grades.value_counts()
                                counts = pd.Series({g: counts.get(g, 0) for g in grade_order if g in counts})
                                fig = px.bar(
                                    x=counts.index,
                                    y=counts.values,
                                    labels={'x': 'Grade', 'y': 'Students'},
                                    color_discrete_sequence=["#66ccff"],
                                    title=f"{subject} Grades"
                                )
                                st.plotly_chart(fig, use_container_width=True)

                    if i + 1 < len(subject_grade_cols):
                        with sub_col2:
                            subject = subject_grade_cols[i + 1][:-6]
                            grades = df_marks[subject + " Grade"].dropna().str.upper().str.strip()
                            if not grades.empty:
                                counts = grades.value_counts()
                                counts = pd.Series({g: counts.get(g, 0) for g in grade_order if g in counts})
                                fig = px.bar(
                                    x=counts.index,
                                    y=counts.values,
                                    labels={'x': 'Grade', 'y': 'Students'},
                                    color_discrete_sequence=["#ff9999"],
                                    title=f"{subject} Grades"
                                )
                                st.plotly_chart(fig, use_container_width=True)

                    
                    if i+2 < len(subject_grade_cols):
                        with sub_col3:
                            subject = subject_grade_cols[i+2][:-6]
                            grades = df_marks[subject + " Grade"].dropna()
                            if not grades.empty:
                                counts = grades.value_counts().sort_index()
                                fig = px.bar(
                                    x=counts.index,
                                    y=counts.values,
                                    labels={'x':'Grade', 'y':'Students'},
                                    color_discrete_sequence=["#ffa07a"],
                                    title=f"{subject} Grades"
                                )
                                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("No subject grade data available.")            

            st.success("✅ Full Graphic View Loaded Successfully!")

        elif view_option == "🎉 Celebration Poster Generator":
            from PIL import Image, ImageDraw, ImageFont
            import io, textwrap
            import streamlit as st

            # Custom CSS for larger, styled text in Streamlit UI
            st.markdown("""
                <style>
                .big-title { font-size: 48px !important; font-weight: bold; color: #ff9933; text-align: center; }
                .subheader { font-size: 28px !important; font-weight: bold; color: #333333; }
                .label { font-size: 20px !important; font-weight: 500; color: #555555; }
                </style>
            """, unsafe_allow_html=True)

            # Header
            st.markdown('<p class="big-title">🎉 Celebration Poster Generator</p>', unsafe_allow_html=True)
            st.markdown(
                '<p class="subheader">Auto-filled toppers by stream ⬇️ – edit names, percentages, class & session, and upload photos!</p>',
                unsafe_allow_html=True
            )

            # 1. School info & logo
            st.markdown('<p class="label">🔆 Upload School Logo (PNG/JPG) [Optional]</p>', unsafe_allow_html=True)
            school_logo = st.file_uploader("", type=["png","jpg","jpeg"], key="school_logo")

            st.markdown('<p class="label">🏫 School Name</p>', unsafe_allow_html=True)
            poster_school_name = st.text_input("", value=school_name, key="school_name")

            st.markdown('<p class="label">📍 School Address</p>', unsafe_allow_html=True)
            poster_school_address = st.text_input("", value="Your School Address", key="school_address")

            # **New inputs: Class & Session**
            st.markdown('<p class="label">📖 Class</p>', unsafe_allow_html=True)
            poster_class = st.text_input("", value="XII-CBSE", key="poster_class")

            st.markdown('<p class="label">📅 Session</p>', unsafe_allow_html=True)
            poster_session = st.text_input("", value="2024-2025", key="poster_session")

            # 2. Streams input
            st.markdown('<p class="label">📚 Enter Streams (comma-separated or "and")</p>', unsafe_allow_html=True)
            raw = st.text_input(
                "",
                value=", ".join(sorted(df_marks["Stream"].unique()))
            )
            # split on commas OR the word “and”
            streams = [
                s.strip()
                for s in re.split(r',\s*|\s+and\s+', raw, flags=re.IGNORECASE)
                if s.strip()
]
            # 3. Compute top 3 per stream
            toppers_by_stream = {}
            for stream in streams:
                df_s = df_marks[df_marks["Stream"]==stream].sort_values("Best Five Total",ascending=False).head(3)
                toppers_by_stream[stream] = list(zip(
                    df_s["Name"].fillna("").tolist(),
                    df_s["Percentage"].astype(str).tolist()
                ))

            st.markdown("---")
            st.markdown('<p class="subheader">⚙️ Toppers Configuration (Edit if Needed)</p>', unsafe_allow_html=True)

            # 4. Collect topper info
            toppers_info = {}
            for stream in streams:
                st.markdown(f'<p class="subheader">✏️ {stream} Toppers</p>', unsafe_allow_html=True)
                cols = st.columns(3)
                pre = toppers_by_stream.get(stream, [])
                infos = []
                for i, col in enumerate(cols, start=1):
                    default_name, default_pct = ("","")
                    if i-1 < len(pre):
                        default_name, default_pct = pre[i-1]
                    with col:
                        st.markdown(f'<p class="label">{stream} #{i} Name</p>', unsafe_allow_html=True)
                        name = st.text_input("", value=default_name, key=f"{stream}_name_{i}")
                        st.markdown(f'<p class="label">{stream} #{i} %</p>', unsafe_allow_html=True)
                        pct = st.text_input("", value=default_pct, key=f"{stream}_pct_{i}")
                        st.markdown(f'<p class="label">{stream} #{i} Photo</p>', unsafe_allow_html=True)
                        photo = st.file_uploader("", type=["png","jpg","jpeg"], key=f"{stream}_photo_{i}")
                    infos.append({"name": name, "pct": pct, "photo": photo})
                toppers_info[stream] = infos

            # 5. Colors
            st.markdown("---")
            st.markdown('<p class="subheader">🎨 Customize Poster Colors</p>', unsafe_allow_html=True)
            background_color = st.color_picker("Poster Background Color", "#f7f9fc")
            text_color       = st.color_picker("Text Color", "#000000")
            accent_color     = st.color_picker("Accent Color (Highlights)", "#ff9933")
            stream_box_color = st.color_picker("Stream Box Color", "#ffffff")
            border_color     = st.color_picker("Border Color", "#cccccc")

            # Load assets
            try:
                congratulations_img = Image.open("assets/congratulations.png").convert("RGBA")
                trophy_img          = Image.open("assets/trophy.png").convert("RGBA")
            except Exception as e:
                st.error(f"Asset loading error: {e}")
                congratulations_img = trophy_img = None

            # Helpers to wrap/fit text
            def wrap_text(text, font, max_w, draw):
                if draw.textlength(text,font=font)<=max_w:
                    return [text]
                words, lines = text.split(), []
                line = ""
                for w in words:
                    test = (line+" "+w).strip()
                    if draw.textlength(test,font=font)<=max_w:
                        line = test
                    else:
                        lines.append(line); line = w
                lines.append(line)
                return lines

            def fit_font(text, path, size, max_w, draw):
                fsize = size
                font = ImageFont.truetype(path,fsize)
                while draw.textlength(text,font=font)>max_w and fsize>10:
                    fsize -= 2
                    font = ImageFont.truetype(path,fsize)
                return font

            # 6. Generate Poster
            if st.button("✨ Generate Poster", use_container_width=True):
                if not poster_school_name or not poster_school_address:
                    st.warning("Please fill in School Name & Address.")
                else:
                    W = 2000
                    H = 1300 + len(streams)*600
                    margin = 120
                    max_w = W - 2*margin

                    poster = Image.new("RGB",(W,H),background_color)
                    draw = ImageDraw.Draw(poster)

                    # Load fonts
                    try:
                        tpath, rpath = "Roboto-Bold.ttf","Roboto-Regular.ttf"
                        ft_title=ImageFont.truetype(tpath,140)
                        ft_sub  =ImageFont.truetype(rpath,70)
                        ft_sm   =ImageFont.truetype(rpath,50)
                    except:
                        tpath, rpath = "arialbd.ttf","arial.ttf"
                        ft_title=ImageFont.truetype(tpath,140)
                        ft_sub  =ImageFont.truetype(rpath,70)
                        ft_sm   =ImageFont.truetype(rpath,50)

                    y = 120

                    # Logo
                    if school_logo:
                        logo=Image.open(school_logo).convert("RGBA")
                        logo.thumbnail((300,300))
                        poster.paste(logo,(50,40),mask=logo)

                    # School Name
                    for line in wrap_text(poster_school_name.upper(),ft_title,max_w,draw):
                        draw.text((W/2,y),line,font=ft_title,fill=text_color,anchor="ms")
                        y += ft_title.getbbox(line)[3]-ft_title.getbbox(line)[1] + 12

                    # Address
                    for line in wrap_text(poster_school_address,ft_sub,max_w,draw):
                        draw.text((W/2,y),line,font=ft_sub,fill=text_color,anchor="ms")
                        y += ft_sub.getbbox(line)[3]-ft_sub.getbbox(line)[1] + 10

                    # **Class & Session**
                    draw.text((W/2,y), f"Class: {poster_class}",   font=ft_sub, fill=text_color, anchor="ms")
                    y += ft_sub.getbbox(poster_class)[3]-ft_sub.getbbox(poster_class)[1] + 8
                    draw.text((W/2,y), f"Session: {poster_session}", font=ft_sub, fill=text_color, anchor="ms")
                    y += ft_sub.getbbox(poster_session)[3]-ft_sub.getbbox(poster_session)[1] + 30

                    # Congrats image or fallback
                    if congratulations_img:
                        congratulations_img.thumbnail((1400,400))
                        poster.paste(
                            congratulations_img,
                            ((W-congratulations_img.width)//2, y),
                            mask=congratulations_img
                        )
                        y += congratulations_img.height + 80
                    else:
                        draw.text((W/2,y),"🎉 Congratulations Students! 🎉",
                                font=ft_title,fill=accent_color,anchor="ms")
                        y += 160

                    # Stream Toppers...
                    for stream in streams:
                        # header box
                        draw.rounded_rectangle([margin,y,W-margin,y+110],radius=24,
                                            fill=stream_box_color,outline=border_color,width=4)
                        draw.text((W/2,y+55),stream.upper(),
                                font=ft_sub,fill=text_color,anchor="mm")
                        if trophy_img:
                            t=trophy_img.copy(); t.thumbnail((100,100))
                            poster.paste(t,(margin,y),mask=t)
                            poster.paste(t,(W-margin-100,y),mask=t)

                        y += 160
                        x0 = margin+60
                        gap = (W-2*margin-120)//3
                        card_w = gap-30
                        ft_bold = ImageFont.truetype(tpath, size=50)  # For percentage boldness

                        for idx,info in enumerate(toppers_info[stream]):
                            x = x0 + idx*gap
                            # photo
                            if info["photo"]:
                                img=Image.open(info["photo"]).convert("RGBA")
                                img.thumbnail((330,330))
                                mask=Image.new("L",img.size,0)
                                md=ImageDraw.Draw(mask)
                                md.ellipse((0,0,img.size[0],img.size[1]),fill=255)
                                img=Image.composite(img,Image.new("RGBA",img.size),mask)
                                poster.paste(img,(x,y),mask=img)

                            # name
                            name = info["name"] or "Topper"
                            nf   = fit_font(name,rpath,ft_sm.size,card_w,draw)
                            draw.text((x+gap/4,y+340),name,font=nf,fill=text_color,anchor="mm")

                            # pct
                            pct = (info["pct"] or "")+"%"
                            pf  = fit_font(pct,rpath,ft_sm.size,card_w,draw)
                            draw.text((x+gap/4,y+400),pct,font=ft_bold,fill=accent_color,anchor="mm")

                        y += 440

                    # Display & Download
                    st.image(poster,use_container_width=True)
                    buf=io.BytesIO()
                    poster.save(buf,format="PNG"); buf.seek(0)
                    st.download_button("📥 Download Poster",buf,"celebration_poster.png","image/png")




else:
    st.warning("Please upload a valid CBSE TXT file to continue.")


    