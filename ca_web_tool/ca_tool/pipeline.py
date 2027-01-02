"""Run extraction, decode, and Excel writing for one input."""
from datetime import datetime
from pathlib import Path

from .decode import decode_all
from .extract import collect_inputs
from .workbook import build_workbook, next_report_path


def output_folder_for(source):
    source = Path(source).resolve()
    return source if source.is_dir() else source.parent


def run_report(source, output_folder=None, progress=None):
    source = Path(source).resolve()
    folder = Path(output_folder).resolve() if output_folder else output_folder_for(source)
    folder.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    work = folder / f'_ca_extract_{stamp}'
    if progress:
        progress(f'Reading {source}')
    assessment, tmf_paths = collect_inputs(source, work, progress)
    if not tmf_paths:
        raise RuntimeError('No TMF file was found. Check  the input and try again.'.replace('  ', ' '))
    sites = decode_all(tmf_paths, progress)
    stats = {}
    for site in sites:
        for item in site['file_stats']:
            stats[item['path']] = item['records']
    for row in assessment:
        if row['kind'] == 'tmf' and row['path'] in stats:
            row['records'] = stats[row['path']]
            row['status'] = 'decoded'
            row['detail'] = f"{stats[row['path']]:,} TMF records"
    label = sites[0]['thana_code'] if len(sites) == 1 else 'Combined'
    report = next_report_path(folder, label or 'Combined')
    if progress:
        progress(f'Writing {report.name}')
    build_workbook(sites, assessment, report)
    if progress:
        progress(f'Report written to {report}')
    return {
        'report': str(report),
        'folder': str(folder),
        'tmf_files': len(tmf_paths),
        'sites': [site['thana_code'] for site in sites],
        'capability_ues': sum(site['capability_ues'] for site in sites),
        'trace_ids': sum(site['unique_trace_ids'] for site in sites),
        'assessed_files': len(assessment),
    }
