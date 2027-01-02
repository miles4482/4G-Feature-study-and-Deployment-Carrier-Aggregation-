"""Find TMF files inside a folder, zip, or other archive."""
import bz2
import gzip
import lzma
import os
import re
import shutil
import tarfile
import zipfile
from pathlib import Path

NE_RE = re.compile(r'\[NE=([^\]]+)\]', re.I)
TID_RE = re.compile(r'\[TID=([^\]]+)\]', re.I)
TIM_RE = re.compile(r'\[TIM=([^\]]+)\]', re.I)

ARCHIVE_SUFFIXES = (
    '.zip', '.tar', '.tar.gz', '.tgz', '.tar.bz2', '.tbz2', '.tar.xz', '.txz',
    '.gz', '.bz2', '.xz', '.7z', '.rar',
)


def file_kind(path):
    name = path.name.lower()
    if name.endswith('.tmf'):
        return 'tmf'
    for suffix in ARCHIVE_SUFFIXES:
        if name.endswith(suffix):
            return 'archive'
    return 'other'


def site_fields(name):
    ne = NE_RE.search(name)
    tid = TID_RE.search(name)
    tim = TIM_RE.search(name)
    site = ne.group(1).strip() if ne else ''
    return {
        'site_code': site,
        'thana_code': site[:7] if site else '',
        'short_tag': site[:5] if site else '',
        'tid': tid.group(1).strip() if tid else '',
        'tim': tim.group(1).strip() if tim else '',
    }


def _safe_target(root, member_name):
    root = root.resolve()
    target = (root / member_name).resolve()
    if target != root and root not in target.parents:
        raise ValueError(f'Archive member escapes the extract folder: {member_name}')
    return target


def _extract_zip(archive, dest):
    with zipfile.ZipFile(archive) as zf:
        for info in zf.infolist():
            target = _safe_target(dest, info.filename)
            if info.is_dir() or info.filename.endswith('/'):
                target.mkdir(parents=True, exist_ok=True)
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(info) as src, open(target, 'wb') as out:
                shutil.copyfileobj(src, out, 1024 * 1024)


def _extract_tar(archive, dest):
    with tarfile.open(archive) as tf:
        for member in tf.getmembers():
            target = _safe_target(dest, member.name)
            if member.isdir():
                target.mkdir(parents=True, exist_ok=True)
                continue
            if not member.isfile():
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            src = tf.extractfile(member)
            if src is None:
                continue
            with src, open(target, 'wb') as out:
                shutil.copyfileobj(src, out, 1024 * 1024)


def _extract_single(archive, dest, opener):
    name = archive.name
    for suffix in ('.gz', '.bz2', '.xz'):
        if name.lower().endswith(suffix):
            name = name[: -len(suffix)]
            break
    target = _safe_target(dest, name or (archive.stem + '.out'))
    target.parent.mkdir(parents=True, exist_ok=True)
    with opener(archive, 'rb') as src, open(target, 'wb') as out:
        shutil.copyfileobj(src, out, 1024 * 1024)


def _extract_7z(archive, dest):
    import py7zr
    with py7zr.SevenZipFile(archive, 'r') as zf:
        for name in zf.getnames():
            _safe_target(dest, name)
        zf.extractall(path=dest)


def extract_archive(archive, dest):
    dest.mkdir(parents=True, exist_ok=True)
    lower = archive.name.lower()
    if lower.endswith('.zip'):
        _extract_zip(archive, dest)
    elif lower.endswith(('.tar', '.tar.gz', '.tgz', '.tar.bz2', '.tbz2', '.tar.xz', '.txz')):
        _extract_tar(archive, dest)
    elif lower.endswith('.gz') and not lower.endswith('.tar.gz'):
        _extract_single(archive, dest, gzip.open)
    elif lower.endswith('.bz2') and not lower.endswith('.tar.bz2'):
        _extract_single(archive, dest, bz2.open)
    elif lower.endswith('.xz') and not lower.endswith('.tar.xz'):
        _extract_single(archive, dest, lzma.open)
    elif lower.endswith('.7z'):
        _extract_7z(archive, dest)
    elif lower.endswith('.rar'):
        raise ValueError('RAR needs an external extractor. Save the TMF files or place them in a zip.')
    else:
        raise ValueError(f'Unsupported archive: {archive.name}')


def looks_like_tmf(path):
    if path.name.lower().endswith('.tmf'):
        return True
    try:
        with open(path, 'rb') as fh:
            head = fh.read(65536)
    except OSError:
        return False
    return b'msg0' in head


def collect_inputs(source, work_dir, progress=None):
    """Return assessment rows and TMF paths.

    source may be a file or a folder. Archives are extracted under work_dir.
    Every file found is assessed.
    """
    source = Path(source).resolve()
    work_dir = Path(work_dir).resolve()
    work_dir.mkdir(parents=True, exist_ok=True)
    assessment = []
    tmf_paths = []
    seen_archives = set()

    def note(path, kind, status, detail, extra=None):
        row = {
            'path': str(path),
            'name': path.name,
            'kind': kind,
            'size': path.stat().st_size if path.exists() and path.is_file() else 0,
            'status': status,
            'detail': detail,
            'site_code': '',
            'tid': '',
            'records': None,
        }
        if extra:
            row.update(extra)
        assessment.append(row)
        return row

    def walk(folder, depth):
        if depth > 12:
            note(folder, 'folder', 'stopped', 'Archive nesting passed 12 levels')
            return
        try:
            entries = sorted(folder.iterdir(), key=lambda p: p.name.lower())
        except OSError as exc:
            note(folder, 'folder', 'unreadable', str(exc))
            return
        for path in entries:
            if path.name.startswith('.') or path.name.startswith('_ca_extract'):
                continue
            if path.is_dir():
                walk(path, depth)
                continue
            if not path.is_file():
                continue
            kind = file_kind(path)
            if kind == 'archive':
                key = str(path.resolve())
                if key in seen_archives:
                    continue
                seen_archives.add(key)
                dest = work_dir / f'{path.stem}_{len(seen_archives)}'
                if progress:
                    progress(f'Extracting {path.name}')
                try:
                    extract_archive(path, dest)
                    note(path, 'archive', 'extracted', f'Extracted to {dest}')
                    walk(dest, depth + 1)
                except Exception as exc:
                    note(path, 'archive', 'failed', str(exc))
                continue
            if kind == 'tmf' or looks_like_tmf(path):
                fields = site_fields(path.name)
                note(path, 'tmf', 'found', 'TMF trace file', fields)
                tmf_paths.append(path)
            else:
                note(path, kind, 'skipped', 'Not a TMF file and not an archive')

    if source.is_file():
        staging = work_dir / 'input'
        staging.mkdir(parents=True, exist_ok=True)
        placed = staging / source.name
        if source.resolve() != placed.resolve():
            shutil.copy2(source, placed)
        walk(staging, 0)
    elif source.is_dir():
        walk(source, 0)
    else:
        raise FileNotFoundError(f'Input not found: {source}')

    tmf_paths = sorted(set(tmf_paths), key=lambda p: (site_fields(p.name)['tim'], p.name))
    return assessment, tmf_paths
