========================================
   Image Processing Tool - User Manual
========================================

【Introduction】
This tool is a Python-based image processing utility that supports:
- Image format conversion (JPG ↔ PNG)
- DPI setting and checking
- Exporting PowerPoint slides to images
- Batch processing PPT files

【System Requirements】
- OS: Windows (recommended)
- Python 3.6 or higher
- Required Python libraries: Pillow, pywin32 (auto-installed at startup)
- Important Notice:
  * PPT to image feature requires Microsoft PowerPoint (genuine Office license required)
  * PPT-related functions will not work without PowerPoint installed

【Menu Options】

1. Convert JPG to PNG
   - Select input folder (containing JPG images)
   - Select output folder
   - Naming options: keep original / custom per file / batch prefix

2. Convert PNG to JPG
   - Same as above. Transparent background will be filled with white.

3. Set Image DPI
   - Supports standard DPI: 72, 96, 150, 200, 300, 600
   - Custom DPI values allowed
   - Preserves original format, only modifies DPI metadata

4. Check Image DPI
   - Supports single file or entire folder
   - Displays: format, dimensions, DPI, print size, standard DPI status

5. PPT to Images (Single File)
   - Select one PPT/PPTX file
   - Select output folder
   - Choose export format (PNG / JPG)
   - Set export DPI (affects image resolution)
   - Custom naming options

6. PPT to Images (Batch)
   - Select folder containing multiple PPT/PPTX files
   - Each PPT gets its own subfolder in the output directory
   - Other parameters same as single file mode

7. Exit

【Important Notes】
- Original files are never modified
- Output folder must have write permission
- PowerPoint window will be minimized during export – do not close it manually
- If export fails, check:
  * Genuine Microsoft PowerPoint is installed
  * PPT file is not opened elsewhere
  * Output path contains no illegal characters and has write access

【Troubleshooting】
Q: Missing pywin32 library?
A: The program auto-installs it. If manual install is needed, run:
   pip install -i https://pypi.tuna.tsinghua.edu.cn/simple pywin32

Q: "Invalid class string" error when exporting PPT?
A: This usually means PowerPoint is not installed or is corrupted. Please install genuine Microsoft Office with PowerPoint component.

Q: Image size remains unchanged after setting DPI?
A: DPI is metadata for printing. It does not change pixel dimensions.

【Support】
This tool is provided as freeware without technical support. It is recommended to test functionality in a non-production environment first.

========================================