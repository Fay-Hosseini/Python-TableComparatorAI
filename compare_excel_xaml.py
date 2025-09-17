import pandas as pd
import xml.etree.ElementTree as ET
import time
import os
import json
from dotenv import load_dotenv, find_dotenv
from langchain_google_genai import ChatGoogleGenerativeAI, GoogleGenerativeAIEmbeddings
from tqdm import tqdm
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# ---------- Load API Key ----------
try:
    dotenv_path = find_dotenv(raise_error_if_not_found=True)
    load_dotenv(dotenv_path)
    api_key = os.getenv("GOOGLE_API_KEY")
    if not api_key:
        raise ValueError("GOOGLE_API_KEY not found in the .env file.")
except IOError:
    print("Error: .env file not found. Please ensure it's in the same directory as the script.")
    exit()
except ValueError as e:
    print(f"Error: {e}")
    exit()

# ---------- Step 1: Read Excel and XAML ----------
try:
    excel_df = pd.read_excel("sample.xlsx", sheet_name="Sheet1")
    excel_df.columns = excel_df.columns.str.strip()

    tree = ET.parse("sample.xaml")
    root = tree.getroot()

    tables = []
    for table in root.findall('.//Table'):
        rows = []
        for row in table.findall('.//Row'):
            cells = [cell.text.strip() if cell.text else '' for cell in row.findall('.//Cell')]
            rows.append(cells)
        tables.append(rows)

    if not tables:
        print("Error: No tables found in the XAML file.")
        exit()

    xaml_data = tables[0][1:]  # Skip header row
    xaml_df = pd.DataFrame(xaml_data, columns=excel_df.columns)

    # Align column types
    for col in excel_df.columns:
        if xaml_df[col].dtype != excel_df[col].dtype:
            try:
                xaml_df[col] = xaml_df[col].astype(excel_df[col].dtype)
            except (ValueError, TypeError):
                print(f"Warning: Could not convert column '{col}' to {excel_df[col].dtype}")
except FileNotFoundError as e:
    print(f"Error: {e}. Ensure both sample.xlsx and sample.xaml are in the same directory.")
    exit()

# ---------- Step 2: Identify failed rows ----------
max_rows = max(len(excel_df), len(xaml_df))
excel_reset = excel_df.reset_index(drop=True)
xaml_reset = xaml_df.reset_index(drop=True)

# Pad shorter DataFrame
if len(excel_reset) < max_rows:
    excel_reset = pd.concat([excel_reset, pd.DataFrame(columns=excel_reset.columns, index=range(max_rows - len(excel_reset)))], ignore_index=True)
if len(xaml_reset) < max_rows:
    xaml_reset = pd.concat([xaml_reset, pd.DataFrame(columns=xaml_reset.columns, index=range(max_rows - len(xaml_reset)))], ignore_index=True)

results = []
failed_rows_text = []
mismatch_cells = {}

for i in range(max_rows):
    excel_row_empty = all(pd.isna(excel_reset.loc[i]))
    xaml_row_empty = all(pd.isna(xaml_reset.loc[i]))

    if xaml_row_empty and not excel_row_empty:
        results.append("Fail")
        failed_rows_text.append((i, "XAML row is missing"))
        mismatch_cells[i] = list(excel_reset.columns)
    else:
        row_mismatches = []
        for col in excel_reset.columns:
            excel_val = str(excel_reset.at[i, col]) if pd.notna(excel_reset.at[i, col]) else 'MISSING'
            xaml_val = str(xaml_reset.at[i, col]) if pd.notna(xaml_reset.at[i, col]) else 'MISSING'
            if excel_val != xaml_val:
                row_mismatches.append(col)

        if not row_mismatches:
            results.append("Pass")
        else:
            results.append("Fail")
            failed_rows_text.append((i, f"Excel -> { {c: str(excel_reset.at[i,c]) if pd.notna(excel_reset.at[i,c]) else 'MISSING' for c in excel_reset.columns} } | XAML -> { {c: str(xaml_reset.at[i,c]) if pd.notna(xaml_reset.at[i,c]) else 'MISSING' for c in xaml_reset.columns} }"))
            mismatch_cells[i] = row_mismatches

# ---------- Step 3: Setup LLM ----------
llm = ChatGoogleGenerativeAI(model="gemini-1.5-flash", temperature=0.2, google_api_key=api_key)
embeddings = GoogleGenerativeAIEmbeddings(model="models/embedding-001", google_api_key=api_key)

# ---------- Step 4: Generate mismatch reasons ----------
def prepare_row_text(excel_row, xaml_row):
    def clean_row(row):
        return {k: ("MISSING" if pd.isna(v) or v == '' else str(v)) for k,v in row.items()}
    excel_clean = clean_row(excel_row)
    xaml_clean = clean_row(xaml_row)
    return f"Excel -> {excel_clean} | XAML -> {xaml_clean}"

explanations = {}
batch_size = 5

if failed_rows_text:
    for i in tqdm(range(0, len(failed_rows_text), batch_size), desc="Generating mismatch reasons"):
        batch = failed_rows_text[i:i + batch_size]

        rows_for_prompt = []
        for row_idx, text in batch:
            if text == "XAML row is missing":
                row_text = f"Row {row_idx+1}: XAML row is missing | Excel -> { {c: str(excel_reset.at[row_idx,c]) if pd.notna(excel_reset.at[row_idx,c]) else 'MISSING' for c in excel_reset.columns} }"
            else:
                row_text = f"Row {row_idx+1}: {prepare_row_text(excel_reset.iloc[row_idx], xaml_reset.iloc[row_idx])}"
            rows_for_prompt.append(row_text)

        combined_prompt = (
            "Return ONLY a JSON object where each key is 'Row X' and the value is a short reason "
            "for the mismatch, explicitly mentioning differing columns and values. "
            "If a XAML row is entirely missing, indicate 'XAML row is missing'.\n\n" +
            "\n".join(rows_for_prompt)
        )

        try:
            response = llm.invoke(combined_prompt)
            content = response.content.strip()
            start = content.find("{")
            end = content.rfind("}") + 1
            json_str = content[start:end] if start != -1 and end != -1 else "{}"
            batch_json = json.loads(json_str)
            for key, reason in batch_json.items():
                try:
                    row_number = int(key.replace("Row ", "")) - 1
                    explanations[row_number] = reason.strip()
                except Exception:
                    explanations[row_number] = "Error: Explanation not generated."
        except Exception:
            for row_idx, _ in batch:
                explanations[row_idx] = "Error: Explanation not generated."

        time.sleep(2)

# ---------- Step 5: Add Result and Explanation ----------
side_by_side = pd.concat(
    [excel_reset.add_prefix("Excel_"), pd.Series(results, name="Result"), xaml_reset.add_prefix("XAML_")],
    axis=1
)

mismatch_reasons = [explanations.get(idx, "") if r == "Fail" else "" for idx, r in enumerate(results)]
side_by_side["Mismatch Reason"] = mismatch_reasons

# ---------- Step 6: Summary ----------
total_rows = len(results)
passed = results.count("Pass")
failed = results.count("Fail")
fail_rate = round((failed / total_rows) * 100, 2) if total_rows > 0 else 0

summary_df = pd.DataFrame({
    "Metric": ["Total Rows", "Passed Rows", "Failed Rows", "Failure %"],
    "Value": [total_rows, passed, failed, f"{fail_rate}%"]
})

# ---------- Step 7: Save Excel ----------
output_file = "comparison_side_by_side_with_explanations.xlsx"
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    side_by_side.to_excel(writer, sheet_name="Comparison", index=False)
    summary_df.to_excel(writer, sheet_name="Summary", index=False)

# ---------- Step 8: Highlight cells ----------
wb = load_workbook(output_file)
ws = wb["Comparison"]

red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")

for row_idx, result in enumerate(results, start=2):
    if result == "Pass":
        for cell in ws[row_idx]:
            cell.fill = green_fill
    elif result == "Fail" and (row_idx-2) in mismatch_cells:
        for col_name in mismatch_cells[row_idx-2]:
            excel_col_idx = list(side_by_side.columns).index(f"Excel_{col_name}") + 1
            xaml_col_idx = list(side_by_side.columns).index(f"XAML_{col_name}") + 1
            ws.cell(row=row_idx, column=excel_col_idx).fill = red_fill
            ws.cell(row=row_idx, column=xaml_col_idx).fill = red_fill

wb.save(output_file)
print(f"\nComparison saved to '{output_file}' with mismatch reasons and highlighted cells.")
