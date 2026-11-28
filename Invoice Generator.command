#!/bin/bash
# Double-click this file on a Mac. The workbook must sit in this same folder.
SCRIPT_DIR="$( cd "$( dirname "${BASH_SOURCE[0]}" )" && pwd )"
cd "$SCRIPT_DIR" || exit 1

if ! python3 -c "import dateutil, openpyxl, reportlab, PIL" 2>/dev/null; then
  echo "Installing required Python packages..."
  python3 -m pip install --user -r "$SCRIPT_DIR/requirements.txt" || {
    echo "Could not install the Python packages this tool needs."
    if [ -t 0 ]; then
      read -r -p "Press Enter to close..."
    fi
    exit 1
  }
fi

python3 "$SCRIPT_DIR/.source/invoice_generator.py" "$@"
status=$?
if [ -t 0 ]; then
  read -r -p "Press Enter to close..."
fi
exit "$status"
