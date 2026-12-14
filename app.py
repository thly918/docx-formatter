"""Windows Desktop entry point for DOCX Template Formatter."""

from __future__ import annotations

import sys
from docx_formatter.ui.main_window import launch_app

if __name__ == "__main__":
    sys.exit(launch_app())
