# PPTX to PDF Converter

A Python script that recursively searches through folders for PowerPoint (PPTX) files and automatically converts them to PDF format if a corresponding PDF doesn't already exist.

## Requirements

- **Windows OS** (uses COM automation with PowerPoint)
- **Microsoft PowerPoint** installed
- **Python 3.6+**

## Installation

1. Install the required Python package:
```bash
pip install -r requirements.txt
```

Or install directly:
```bash
pip install comtypes
```

## Usage

### Basic Usage (Current Directory)
```bash
python pptx2pdf.py
```

### Specify a Directory
```bash
python pptx2pdf.py "C:\path\to\your\folder"
```

### Examples
```bash
# Convert all PPTX files in Documents folder
python pptx2pdf.py "C:\Users\YourName\Documents"

# Convert all PPTX files in current directory and subdirectories
python pptx2pdf.py .

# Convert all PPTX files starting from a specific project folder
python pptx2pdf.py "C:\Projects\Presentations"
```

## Features

- ✅ Recursively searches through all subdirectories
- ✅ Skips files that already have a corresponding PDF
- ✅ Ignores temporary PowerPoint files (starting with `~$`)
- ✅ Provides detailed progress output
- ✅ Summary statistics at the end
- ✅ Error handling for failed conversions

## Output

The script will:
1. Search for all `.pptx` files in the specified directory and subdirectories
2. Check if a `.pdf` file with the same name exists in the same location
3. Convert the PPTX to PDF if no PDF exists
4. Display a summary of conversions, skips, and any failures

### Example Output
```
PPTX to PDF Converter
============================================================
Searching for PPTX files in: C:\Users\Example\Documents

→ Processing: Presentations\Meeting.pptx
Converting: C:\Users\Example\Documents\Presentations\Meeting.pptx
Output: C:\Users\Example\Documents\Presentations\Meeting.pdf
✓ Successfully converted: Meeting.pptx

⊙ PDF already exists for: Report.pptx

============================================================
SUMMARY
============================================================
Total PPTX files found: 2
Converted to PDF: 1
Skipped (PDF exists): 1
Failed conversions: 0
============================================================
```

## Notes

- The script uses COM automation to control PowerPoint, so it requires PowerPoint to be installed on Windows
- PowerPoint will briefly open during conversion (minimized)
- Temporary PowerPoint files (starting with `~$`) are automatically skipped
- If a PDF already exists with the same name, the conversion is skipped

## Troubleshooting

**Error: "No module named 'comtypes'"**
- Run: `pip install comtypes`

**Error: "Invalid class string"**
- Make sure Microsoft PowerPoint is installed on your system

**PowerPoint stays open after script**
- The script should automatically close PowerPoint. If it remains open, you can manually close it.

## License

This project is licensed under the **BSD 3-Clause License**.

See the `LICENSE` file for the full text.
