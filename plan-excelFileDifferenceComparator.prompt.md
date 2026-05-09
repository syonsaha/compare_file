## Plan: Excel File Difference Comparator

Create a Python script that takes two Excel files as input, compares their contents side by side, and outputs a new Excel file highlighting differences in pink.

**TL;DR** - Implement a command-line tool using openpyxl to load, compare, and merge two Excel workbooks into a single output file with visual diff indicators, including both value and formatting differences.

**Steps**
1. Set up the project: Create a Python script (e.g., compare_file2.py) and install openpyxl library.
2. Parse command-line arguments: Accept paths for two input Excel files and one output file.
3. Load workbooks: Use openpyxl to load the two input files, handling errors for missing files or unsupported formats.
4. Identify sheets to compare: Collect all unique sheet names from both files.
5. For each sheet, build a combined diff sheet:
   - Determine max rows and columns across both sheets.
   - Create headers for File 1 and File 2 sections.
   - Copy cell values from each file to respective columns in the output sheet.
   - Compare cell values and formatting (e.g., font, borders, fill, alignment) between corresponding cells.
   - Highlight differing cells in pink using PatternFill.
   - Add status and change type columns for differences.
6. Handle special cases: Account for sheets missing in one file, merged cells, empty cells, and various formatting attributes.
7. Create a summary sheet: Aggregate statistics on compared cells, changes, unique entries per sheet, indicate if there are value differences specifying if they are numeric, and list the locations and details of differences (e.g., column 1 "123.123456" vs column 2 "123.123").
8. Save the output workbook and print summary statistics.

**Relevant files**
- [compare_file2.py](compare_file2.py) — Main script to implement the comparator.
- Existing [compare_file.py](compare_file.py) — Reference implementation for detailed comparison logic, including formatting diffs and merged cell handling.

**Verification**
1. Test with sample Excel files (e.g., compare_file1.xlsx and compare_file2.xlsx): Run the script and verify the output file shows side-by-side data with pink highlights on differences.
2. Check edge cases: Files with different sheet counts, merged cells, or formatting variations.
3. Validate output: Ensure the new Excel file opens correctly and differences are visually clear.

**Decisions**
- Use openpyxl for Excel manipulation due to its support for reading/writing .xlsx files and styling.
- Highlight differences in pink (hex: FFFFC0CB) for visibility.
- Compare cell values and formatting (e.g., font, borders, fill, alignment) between corresponding cells.
- Assume .xlsx format; handle errors for unsupported types.
- Output in a single workbook with one sheet per input sheet plus a summary sheet.
- Include status indicators: "Changed", "Only in File 1", "Only in File 2".

**Further Considerations**
1. Formatting differences will be highlighted in addition to value differences.
2. How to handle Excel files with very large datasets (performance considerations)?
3. Add options for ignoring certain differences, like whitespace or case sensitivity?