import requests
import re
import datetime
import tkinter as tk
import os
import subprocess
import sys
from docx.enum.text import WD_LINE_SPACING
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx import Document

# --- Step 1: Fetch the Daily Rambam reference from the Sefaria calendar API ---


z = datetime.datetime.now().strftime("%Y-%m-%d")

# --- Step 1: Fetch the Daily Rambam reference from the Sefaria calendar API ---

# Define the URL for the Sefaria calendar API

def get_he_date(z):
    """
    Fetch the Hebrew date for a given Gregorian date from the Sefaria calendar API.
    
    Args:
        z: The date in YYYY-MM-DD format.
    
    Returns:
        A string representing the Hebrew date in the format "day month year".
    """
    url = f"https://www.hebcal.com/converter?cfg=json&date={z}&g2h=1&strict=1"

# Make a GET request to the URL
    response = requests.get(url)

# Parse the JSON response
    data = response.json()  
    day = data['heDateParts']['d']
    month = data['heDateParts']['m']
    year = data['heDateParts']['y']  # Retrieve the Hebrew day part
    fdate = f"{day} {month} {year}"
    return fdate
# Define the URL for the Sefaria calendar API
def get_daily_rambam_ref(z):
    """
    Fetch the Daily Rambam reference and name from the Sefaria calendar API for a given date.
    
    Args:
        z: The date in YYYY-MM-DD format.
    
    Returns:
        A tuple containing the reference and display name of the Daily Rambam.
    """
    url = f"https://www.sefaria.org/api/calendars?year={z[0:4]}&month={z[5:7]}&day={z[8:]}"

# Make a GET request to the URL
    response = requests.get(url)

# Parse the JSON response
    data = response.json()  

# Retrieve the list of calendar items
    calendar_items = data['calendar_items']

# Find the dictionary for the "Daily Rambam" and store its reference and display name
    for item in calendar_items:
        if item['title']['en'] == 'Daily Rambam':
            perek_ref = item['ref'] 
            perek_name = item['displayValue']['he']
            break
    return perek_ref, perek_name    


# --- Step 2: Fetch the Hebrew and English text for the retrieved reference ---
def fetch_hebrew_text(perek_ref):
    # Construct the URL for the Sefaria text API with the specific reference
    url = f"https://www.sefaria.org/api/v3/texts/{perek_ref}"
    response = requests.get(url)
    data = response.json() 
    he_perek = data['versions'][0]['text']
    return he_perek

def fetch_english_text(perek_ref):
    # Construct the URL for the Sefaria text API with the specific reference
    url = f"https://www.sefaria.org/api/v3/texts/{perek_ref}?version=english"
    response = requests.get(url)
    data = response.json() 
    en_perek = data['versions'][0]['text']
    return en_perek

'''
    clean1 = str(he_perek).replace("['", "א.").replace("']", "")# Remove unwanted characters
    clean2 = re.sub(r'<[^>]+>', '', clean1)  # Remove HTML tags

    x = 0
    for y in he_perek:  # Count spaces to determine how many replacements to make
        for char in ["', '"] :  # Remove unwanted whitespace characters
            halacha = ["ב.", "ג.", "ד.", "ה.", "ו.", "ז.", "ח.", "ט.", "י.", "יא.", "יב.", "יג.", "יד.", "טו.", "טז.", "יז.", "יח.", "יט.", "כ.", "כא.", "כב.", "כג.", "כד.", "כה.", "כו.", "כז.", "כח.", "כט.", "ל.", "לא.", "לב.", "לג.", "לד.", "לה.", "לו.", "לז.", "לח.", "לט.", "מ."]
            clean2 = clean2.replace(char, "\n" + halacha[x] +" ", 1)  # Replace unwanted characters with halacha numbers
            x += 1
    return clean2,       
'''

def addparagraph(document, text):  # Add a paragraph with some right-to-left text
    rtl_paragraph = document.add_paragraph(text)
    pPr = rtl_paragraph._element.get_or_add_pPr()
    bidi = OxmlElement('w:bidi')
    pPr.append(bidi)
    rtl_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT


def addheader(document, text, num):  # Add a paragraph with some right-to-left text
    rtl_paragraph = document.add_heading(text, level=num)
    pPr = rtl_paragraph._element.get_or_add_pPr()
    bidi = OxmlElement('w:bidi')
    pPr.append(bidi)
    rtl_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER  
    rtl_paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE  # Set single line spacing  
# Create a new Word document


def creat_document(date, he_text, en_text, perek_n,text_size=12):
    document = Document()
    addheader(document, f'ב"ה רמב"ם יומי, {date}, {perek_n}', 1)
    table = document.add_table(rows=1, cols=2)  
    table.autofit = False  # Allows us to set column widths manually
    # Set the column widths 
    table.columns[0].width = Inches(5.4)  # English column width
    table.columns[1].width = Inches(2.4)  # Hebrew column width
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    section = document.sections[0]
    section.top_margin = Inches(-0.3)
    section.bottom_margin = Inches(-0.3)
    # Populate the table with the text
    halacha = ["א.","ב.", "ג.", "ד.", "ה.", "ו.", "ז.", "ח.", "ט.", "י.", "יא.", "יב.", "יג.", "יד.", "טו.", "טז.", "יז.", "יח.", "יט.", "כ.", "כא.", "כב.", "כג.", "כד.", "כה.", "כו.", "כז.", "כח.", "כט.", "ל.", "לא.", "לב.", "לג.", "לד.", "לה.", "לו.", "לז.", "לח.", "לט.", "מ."]
    for i in range(len(he_text)):
        row_cells = table.add_row().cells
        eng_cell = row_cells[0]
        p_eng = eng_cell.paragraphs[0]
        p_eng.paragraph_format.line_spacing = 0.9
        run_eng = p_eng.add_run(f"{i+1}. {en_text[i]}")
        run_eng.font.name = 'Palatino Linotype'
        run_eng.font.size = Pt(text_size)

        # Cell for the Hebrew text (right column)
        heb_cell = row_cells[1]
        p_heb = heb_cell.paragraphs[0]
        run_heb = p_heb.add_run(halacha[i] +" " + he_text[i].strip() )  # Add halacha number
        run_heb.font.name = 'FbCampus Medium'
        run_heb.font.size = Pt(text_size)
        pPr = p_heb._element.get_or_add_pPr()
        bidi = OxmlElement('w:bidi')
        pPr.append(bidi)
        p_heb.alignment = WD_ALIGN_PARAGRAPH.LEFT
        
    document.save(f'dailyRambam{date}.docx')
    os.startfile(f"dailyRambam{date}.docx")



 # Call the function to create the document
def final(z,text_size):
    date = get_he_date(z)
    perek_ref, perek_name = get_daily_rambam_ref(z)
    heabrew = fetch_hebrew_text(perek_ref)
    english = fetch_english_text(perek_ref)
    heabrew = [re.sub(r'<[^>]+>', '', para) for para in heabrew]  # Clean HTML tags
    english = [re.sub(r'<[^>]+>', '', para) for para in english]  # Clean HTML tags
    creat_document(date, heabrew, english, perek_name, text_size)


root = tk.Tk()
root.title("Rambam Document Creator")
root.geometry("300x200")
root.iconphoto(False, tk.PhotoImage(file="icon.png"))  # Ensure you have an icon file named 'icon.png'
label = tk.Label(root, text="Enter Date (YYYY-MM-DD):")
label.pack(pady=10)
entry = tk.Entry(root, width=20)
entry.pack(pady=5)
entry.insert(0, datetime.datetime.now().strftime("%Y-%m-%d"))
label = tk.Label(root, text="text size:")
label.pack(pady=5)
entry_size = tk.Entry(root, width=2)
entry_size.pack(pady=5)
entry_size.insert(0, "12")  # Default text size
button = tk.Button(root, text="Create Document", command=lambda: final(entry.get(),int(entry_size.get())))
button.pack(pady=20)
root.mainloop()  # Start the Tkinter event loop