"""WSGI entry for the CA trace report tool."""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))

from ca_tool.server import app

if __name__ == '__main__':
    from ca_tool.server import main
    main()
