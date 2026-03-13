# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/claude-code) when working with code in this repository.

## Project Overview

This is a new Python project named `pictureExcel`, created with PyCharm. The project is in early development stages and currently contains only a starter template file.

## Development Environment

- **IDE**: PyCharm
- **Python**: Version 3.x
- **Platform**: macOS (Darwin)

## Common Commands

```bash
# Run the main script
python main.py

# Install dependencies (when requirements.txt is added)
pip install -r requirements.txt

# Run tests (when test framework is added)
pytest                    # or python -m unittest
```

## Project Structure

```
pictureExcel/
├── main.py              # Entry point (currently a template)
└── .idea/               # PyCharm IDE configuration
```

## Notes

This appears to be a project related to manipulating images and Excel spreadsheets based on the name `pictureExcel`. When implementing features, consider:
- Image processing libraries (PIL/Pillow, OpenCV)
- Excel manipulation libraries (openpyxl, xlsxwriter, pandas)
- File I/O patterns for handling images and spreadsheet data
