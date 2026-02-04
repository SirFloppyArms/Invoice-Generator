#!/bin/bash
SCRIPT_DIR="$( cd "$( dirname "${BASH_SOURCE[0]}" )" && pwd )"
cd "$SCRIPT_DIR"

# Check and install missing packages if needed
python3 -c "import dateutil, openpyxl, reportlab, PIL" 2>/dev/null || \
  python3 -m pip install --user python-dateutil openpyxl reportlab Pillow

# Run the application
python3 .source/invoice_generator.py
