#!/usr/bin/env python3
"""Start the CA trace report web tool, or build one report from the command line."""
import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))


def main():
    parser = argparse.ArgumentParser(description='Carrier aggregation report tool')
    parser.add_argument('--folder', help='Folder or file to assess. The Excel report is written in the same folder.')
    parser.add_argument('--host', default='127.0.0.1')
    parser.add_argument('--port', type=int, default=8765)
    args = parser.parse_args()
    if args.folder:
        from ca_tool.pipeline import run_report
        result = run_report(args.folder, progress=print)
        print(result['report'])
        return
    from ca_tool.server import app
    host = args.host
    port = args.port
    app.run(host=host, port=port, threaded=True)


if __name__ == '__main__':
    main()
