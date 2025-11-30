#!/usr/bin/env python3
"""
PPTX to PDF Converter
Recursively searches for PPTX files and converts them to PDF if no corresponding PDF exists.
"""

import os
import sys
from pathlib import Path
from comtypes.client import CreateObject


def convert_pptx_to_pdf(pptx_path, pdf_path):
    """
    Convert a PowerPoint file to PDF using COM automation (Windows only).
    
    Args:
        pptx_path: Path to the PPTX file
        pdf_path: Path where the PDF should be saved
    
    Returns:
        bool: True if conversion successful, False otherwise
    """
    try:
        # Get absolute paths
        pptx_path = os.path.abspath(pptx_path)
        pdf_path = os.path.abspath(pdf_path)
        
        print(f"Converting: {pptx_path}")
        print(f"Output: {pdf_path}")
        
        # Create PowerPoint application object
        powerpoint = CreateObject("Powerpoint.Application")
        powerpoint.Visible = 1
        
        # Open the presentation
        presentation = powerpoint.Presentations.Open(pptx_path, WithWindow=False)
        
        # Save as PDF (format type 32 is PDF)
        presentation.SaveAs(pdf_path, 32)
        
        # Close the presentation
        presentation.Close()
        
        # Quit PowerPoint
        powerpoint.Quit()
        
        print(f"✓ Successfully converted: {os.path.basename(pptx_path)}")
        return True
        
    except Exception as e:
        print(f"✗ Error converting {pptx_path}: {str(e)}", file=sys.stderr)
        return False


def find_and_convert_pptx_files(root_directory):
    """
    Recursively search for PPTX files and convert them to PDF if no PDF exists.
    
    Args:
        root_directory: The root directory to start searching from
    """
    root_path = Path(root_directory)
    
    if not root_path.exists():
        print(f"Error: Directory '{root_directory}' does not exist.")
        return
    
    if not root_path.is_dir():
        print(f"Error: '{root_directory}' is not a directory.")
        return
    
    print(f"Searching for PPTX files in: {root_path}\n")
    
    # Counter for statistics
    total_pptx = 0
    converted = 0
    skipped = 0
    failed = 0
    
    # Recursively find all PPTX files
    for pptx_file in root_path.rglob("*.pptx"):
        # Skip temporary PowerPoint files (start with ~$)
        if pptx_file.name.startswith("~$"):
            continue
        
        total_pptx += 1
        
        # Construct the expected PDF filename
        pdf_file = pptx_file.with_suffix(".pdf")
        
        if pdf_file.exists():
            print(f"⊙ PDF already exists for: {pptx_file.name}")
            skipped += 1
        else:
            print(f"\n→ Processing: {pptx_file.relative_to(root_path)}")
            
            if convert_pptx_to_pdf(str(pptx_file), str(pdf_file)):
                converted += 1
            else:
                failed += 1
            
            print()
    
    # Print summary
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    print(f"Total PPTX files found: {total_pptx}")
    print(f"Converted to PDF: {converted}")
    print(f"Skipped (PDF exists): {skipped}")
    print(f"Failed conversions: {failed}")
    print("=" * 60)


def main():
    """Main entry point for the script."""
    if len(sys.argv) > 1:
        root_directory = sys.argv[1]
    else:
        # Use current directory if no argument provided
        root_directory = "."
    
    print("PPTX to PDF Converter")
    print("=" * 60)
    
    find_and_convert_pptx_files(root_directory)


if __name__ == "__main__":
    main()
