

# Excel vs XAML Comparison Script

## Overview

This Python script compares data between an Excel sheet and a XAML table. It identifies mismatched rows and columns, generates explanations using Google’s Gemini LLM, and outputs a **side-by-side Excel file** with highlights and mismatch reasons.

**Key Features:**

* Compares Excel and XAML row by row.
* Flags mismatched rows and missing XAML rows.
* Uses Google Gemini LLM to generate human-readable explanations for mismatches.
* Highlights mismatched cells in red and passing cells in green.
* Generates a summary sheet with total rows, passed rows, failed rows, and failure percentage.

---

## Workflow Diagram 

```
+-------------------+        +--------------------+
|   Excel File      |        |     XAML File      |
|  sample.xlsx      |        |  sample.xaml       |
+---------+---------+        +---------+----------+
          |                            |
          v                            v
+-------------------+        +--------------------+
| Excel DataFrame    |        | XAML DataFrame     |
| (pandas)           |        | (pandas)           |
+---------+----------+        +---------+----------+
          \                          /
           \                        /
            \                      /
             v                    v
          +--------------------------+
          | Align Columns & Pad Rows |
          +------------+-------------+
                       |
                       v
           +--------------------------+
           | Compare Rows & Identify  |
           | Mismatches               |
           +------------+-------------+
                        |
                        v
           +--------------------------+
           | Prepare LLM Prompt for   |
           | Failed Rows              |
           +------------+-------------+
                        |
                        v
           +--------------------------+
           | ChatGoogleGenerativeAI   |
           | Generates Explanations   |
           +------------+-------------+
                        |
                        v
           +--------------------------+
           | Merge Explanations with  |
           | Side-by-Side DataFrame   |
           +------------+-------------+
                        |
                        v
           +--------------------------+
           | Highlight Cells (Red/Green)|
           +------------+-------------+
                        |
                        v
           +--------------------------+
           | Save Final Excel File     |
           | comparison_side_by_side_ |
           | with_explanations.xlsx   |
           +--------------------------+
```

**Explanation:**

1. Excel and XAML files are read into Pandas DataFrames.
2. Columns are aligned, and shorter DataFrames are padded.
3. Each row is compared; mismatched or missing rows are flagged.
4. Failed rows are sent in batches to Google Gemini LLM for explanations.
5. LLM output is merged into a side-by-side DataFrame.
6. Mismatched cells are highlighted in red, passing cells in green.
7. Final Excel output contains comparison, mismatch explanations, and a summary sheet.

---

### Python Version

* Python 3.10 or higher.

### Packages

```bash
pip install pandas openpyxl python-dotenv tqdm langchain-google-genai
```

### Files Needed

* `sample.xlsx` – Excel file with reference data.
* `sample.xaml` – XAML file to compare.
* `.env` – Environment file with Google API key:

```
GOOGLE_API_KEY=your_google_api_key_here
```

## Usage

1. Place all files in the same directory:

```
comparison_script.py
sample.xlsx
sample.xaml
.env
```

2. Run the script:

```bash
python comparison_script.py
```

3. Output:

* `comparison_side_by_side_with_explanations.xlsx`

  * Sheet `Comparison` – side-by-side Excel/XAML comparison with highlights and explanations.
  * Sheet `Summary` – summary metrics: total rows, passed rows, failed rows, failure %.

## Configuration Options

* **Batch size for LLM:** `batch_size = 5`
* **LLM temperature:** `temperature = 0.2` (low randomness for consistent results)
* **Highlight colors:** Change `PatternFill` parameters in the script for Pass/Fail coloring.

## Notes & Tips

* Missing or empty cells in XAML are replaced with `"MISSING"`.
* Entirely missing XAML rows are flagged explicitly.
* Ensure `.env` file exists and contains a valid Google API key.
* For large datasets, adjust `batch_size` to reduce API calls.

## Example Output

| Excel\_ID | Excel\_Name | Excel\_Score | Result | XAML\_ID | XAML\_Name | XAML\_Score | Mismatch Reason                     |
| --------- | ----------- | ------------ | ------ | -------- | ---------- | ----------- | ----------------------------------- |
| 1         | Alice       | 86           | Fail   | 1        | Alice      | 85          | Score mismatch: Excel=86 vs XAML=85 |
| 2         | Bob         | 91           | Pass   | 2        | Bob        | 91          |                                     |
| 6         | Fiona       | 80           | Fail   |          |            |             | XAML row is missing                 |

* **Red cells:** Mismatched values.
* **Green cells:** Rows that match.

## License

This project is open source and free to use. Modify as needed for internal workflows.

---

T