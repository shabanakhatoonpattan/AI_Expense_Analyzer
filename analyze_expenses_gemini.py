import os
import pandas as pd
import openpyxl
from openpyxl.styles import Alignment, PatternFill, Font, Border, Side
import google.generativeai as genai

# -----------------------------
# CONFIGURATION
# -----------------------------
EXCEL_PATH = r"" # 🔹 Replace this with your Excel Path
SHEET_NAME = "Expenses_Data"
SUMMARY_SHEET = "AI_Summary"
API_KEY = ""  # 🔹 Replace this with your Gemini API key
MODEL_NAME = "" # 🔹 Replace this with your Gemini model
LOG_FILE = "ai_debug_log.txt"

# -----------------------------
# LOGGING
# -----------------------------
def log_error(message):
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(message + "\n")

try:
    genai.configure(api_key=API_KEY)

    df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_NAME)
    df_summary = df.describe(include="all").fillna("")

    # Build a simple textual summary
    data_text = df.head(20).to_string()
    prompt = f"""You are a financial data analyst.
Analyze this data and summarize key spending insights in 5 bullet points.
Then provide a short paragraph as 'AI Summary Insight'.

Data:
{data_text}
"""

    model = genai.GenerativeModel(model_name=MODEL_NAME)
    response = model.generate_content(prompt)
    ai_text = response.candidates[0].content.parts[0].text.strip()

    wb = openpyxl.load_workbook(EXCEL_PATH, keep_vba=True)

    if SUMMARY_SHEET in wb.sheetnames:
        ws = wb[SUMMARY_SHEET]
        ws.delete_rows(1, ws.max_row)
    else:
        ws = wb.create_sheet(SUMMARY_SHEET)

    # -----------------------------
    # CARD STYLE FORMATTING
    # -----------------------------
    ws["A1"] = "💡 AI-Generated Financial Summary"
    ws["A1"].font = Font(size=14, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="4F81BD")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells("A1:E1")

    ws["A2"] = ai_text
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws["A2"].font = Font(size=11, color="000000")

    thin_border = Border(left=Side(style="thin"), right=Side(style="thin"),
                         top=Side(style="thin"), bottom=Side(style="thin"))

    for row in ws.iter_rows(min_row=1, max_row=2, min_col=1, max_col=5):
        for cell in row:
            cell.border = thin_border

    ws.column_dimensions["A"].width = 100
    ws.row_dimensions[2].height = 200

    wb.save(EXCEL_PATH)

except Exception as e:
    log_error(f"Error: {str(e)}")
    print("Something went wrong. Check ai_debug_log.txt for errors.")

