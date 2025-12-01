#!/usr/bin/env python3
"""
PPTX to PDF Converter
Recursively searches for PPTX files and converts them to PDF if no corresponding PDF exists.
"""

import os
import sys
from pathlib import Path
from comtypes.client import CreateObject


def convert_pptx_to_pdf(pptx_path, pdf_path, include_hidden=False):
    """
    Convert a PowerPoint file to PDF using COM automation (Windows only).
    
    Args:
        pptx_path: Path to the PPTX file
        pdf_path: Path where the PDF should be saved
        include_hidden: If True, include hidden slides in the PDF
    
    Returns:
        bool: True if conversion successful, False otherwise
    """
    try:
        # Get absolute paths
        pptx_path = os.path.abspath(pptx_path)
        pdf_path = os.path.abspath(pdf_path)
        
        print(f"Converting: {pptx_path}")
        print(f"Output: {pdf_path}")
        if include_hidden:
            print(f"  (including hidden slides)")
        
        # Create PowerPoint application object
        powerpoint = CreateObject("Powerpoint.Application")
        powerpoint.Visible = 1
        
        # Open the presentation
        presentation = powerpoint.Presentations.Open(pptx_path, WithWindow=False)
        
        # Save as PDF (format type 32 is PDF)
        # PrintRange: 1=All, 2=Selection, 3=Current, 4=SlideRange
        # PrintHiddenSlides: 0=False (default), -1=True
        if include_hidden:
            presentation.ExportAsFixedFormat(
                pdf_path, 
                2,  # ppFixedFormatTypePDF
                PrintRange=None,
                RangeType=1,  # ppPrintAll
                PrintHiddenSlides=True
            )
        else:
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
    Creates two PDF versions: one with visible slides only (.pdf) and one with all slides including hidden (.hidden.pdf).
    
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
    converted_visible = 0
    converted_hidden = 0
    skipped_visible = 0
    skipped_hidden = 0
    failed_visible = 0
    failed_hidden = 0
    
    # Recursively find all PPTX files
    for pptx_file in root_path.rglob("*.pptx"):
        # Skip temporary PowerPoint files (start with ~$)
        if pptx_file.name.startswith("~$"):
            continue
        
        total_pptx += 1
        
        # Construct the expected PDF filenames
        pdf_file = pptx_file.with_suffix(".pdf")
        hidden_pdf_file = pptx_file.with_name(pptx_file.stem + ".hidden.pdf")
        
        print(f"\n→ Processing: {pptx_file.relative_to(root_path)}")
        
        # Process regular PDF (visible slides only)
        if pdf_file.exists():
            print(f"  ⊙ Regular PDF already exists: {pdf_file.name}")
            skipped_visible += 1
        else:
            print(f"  → Creating regular PDF (visible slides only)...")
            if convert_pptx_to_pdf(str(pptx_file), str(pdf_file), include_hidden=False):
                converted_visible += 1
            else:
                failed_visible += 1
        
        # Process hidden PDF (all slides including hidden)
        if hidden_pdf_file.exists():
            print(f"  ⊙ Hidden PDF already exists: {hidden_pdf_file.name}")
            skipped_hidden += 1
        else:
            print(f"  → Creating hidden PDF (including hidden slides)...")
            if convert_pptx_to_pdf(str(pptx_file), str(hidden_pdf_file), include_hidden=True):
                converted_hidden += 1
            else:
                failed_hidden += 1
        
        print()
    
    # Print summary
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    print(f"Total PPTX files found: {total_pptx}")
    print(f"\nRegular PDF (visible slides only):")
    print(f"  Converted: {converted_visible}")
    print(f"  Skipped (already exists): {skipped_visible}")
    print(f"  Failed: {failed_visible}")
    print(f"\nHidden PDF (including hidden slides):")
    print(f"  Converted: {converted_hidden}")
    print(f"  Skipped (already exists): {skipped_hidden}")
    print(f"  Failed: {failed_hidden}")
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
