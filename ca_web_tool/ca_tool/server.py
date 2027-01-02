"""Local web tool for carrier aggregation TMF reports."""
import os
import re
import threading
import uuid
from pathlib import Path

from flask import Flask, jsonify, request, send_file, send_from_directory

from .pipeline import run_report

ROOT = Path(__file__).resolve().parent
STATIC = ROOT / 'static'
JOBS = {}
LOCK = threading.Lock()
SAFE_NAME = re.compile(r'[^A-Za-z0-9._\[\]=\-]+')

app = Flask(__name__, static_folder=str(STATIC), static_url_path='/static')
app.config['MAX_CONTENT_LENGTH'] = None


def _job_dir(job_id):
    base = Path(os.environ.get('CA_TOOL_JOBS', '/tmp/ca_trace_jobs'))
    path = base / job_id
    path.mkdir(parents=True, exist_ok=True)
    return path


def _local_request():
    return request.remote_addr in ('127.0.0.1', '::1')


def _valid_job(job_id):
    return bool(job_id) and len(job_id) == 32 and all(ch in '0123456789abcdef' for ch in job_id)


def _set_job(job_id, **fields):
    with LOCK:
        JOBS.setdefault(job_id, {'id': job_id, 'status': 'queued', 'log': []})
        JOBS[job_id].update(fields)


def _progress(job_id):
    def emit(message):
        with LOCK:
            job = JOBS[job_id]
            job['log'].append(message)
            job['message'] = message
    return emit


def _run(job_id, source, output_folder):
    _set_job(job_id, status='running', message='Starting')
    try:
        result = run_report(source, output_folder, _progress(job_id))
        _set_job(job_id, status='done', result=result, message='Report ready')
    except Exception as exc:
        _set_job(job_id, status='failed', message=str(exc))


@app.get('/')
def index():
    return send_from_directory(STATIC, 'index.html')


@app.post('/api/folder')
def start_folder():
    if not _local_request():
        return jsonify({'error': 'Folder path works only when this tool is open on the same computer. Upload the files instead.'}), 403
    payload = request.get_json(force=True, silent=True) or {}
    folder = (payload.get('folder') or '').strip()
    if not folder:
        return jsonify({'error': 'Enter a folder path.'}), 400
    path = Path(folder).expanduser()
    if not path.exists():
        return jsonify({'error': f'Folder not found: {path}'}), 400
    job_id = uuid.uuid4().hex
    _set_job(job_id, status='queued', message='Queued', source=str(path))
    thread = threading.Thread(target=_run, args=(job_id, path, path if path.is_dir() else path.parent), daemon=True)
    thread.start()
    return jsonify({'job': job_id})


@app.post('/api/upload/start')
def upload_start():
    job_id = uuid.uuid4().hex
    folder = _job_dir(job_id) / 'input'
    folder.mkdir(parents=True, exist_ok=True)
    _set_job(job_id, status='uploading', message='Receiving files', folder=str(folder), files=0)
    return jsonify({'job': job_id})


@app.post('/api/upload/chunk')
def upload_chunk():
    job_id = request.headers.get('X-Job-Id', '')
    name = request.headers.get('X-File-Name', '')
    index = request.headers.get('X-Chunk-Index', '0')
    if not _valid_job(job_id):
        return jsonify({'error': 'Upload job is not open.'}), 400
    with LOCK:
        job = JOBS.get(job_id)
    if not job or job.get('status') != 'uploading':
        return jsonify({'error': 'Upload job is not open.'}), 400
    safe = SAFE_NAME.sub('_', Path(name).name) or 'upload.bin'
    folder = Path(job['folder'])
    partial = folder / f'.{safe}.part'
    mode = 'ab' if index != '0' and partial.exists() else 'wb'
    data = request.get_data(cache=False)
    with open(partial, mode) as fh:
        fh.write(data)
    return jsonify({'ok': True, 'bytes': len(data)})


@app.post('/api/upload/finish-file')
def upload_finish_file():
    payload = request.get_json(force=True, silent=True) or {}
    job_id = payload.get('job')
    name = payload.get('name') or ''
    if not _valid_job(job_id):
        return jsonify({'error': 'Upload job is not open.'}), 400
    with LOCK:
        job = JOBS.get(job_id)
    if not job or job.get('status') != 'uploading':
        return jsonify({'error': 'Upload job is not open.'}), 400
    safe = SAFE_NAME.sub('_', Path(name).name) or 'upload.bin'
    folder = Path(job['folder'])
    partial = folder / f'.{safe}.part'
    final = folder / safe
    if not partial.exists():
        return jsonify({'error': f'No data received for {safe}'}), 400
    partial.replace(final)
    with LOCK:
        JOBS[job_id]['files'] = JOBS[job_id].get('files', 0) + 1
    return jsonify({'ok': True, 'name': safe})


@app.post('/api/upload/finish')
def upload_finish():
    payload = request.get_json(force=True, silent=True) or {}
    job_id = payload.get('job')
    if not _valid_job(job_id):
        return jsonify({'error': 'Upload job is not open.'}), 400
    with LOCK:
        job = JOBS.get(job_id)
    if not job or job.get('status') != 'uploading':
        return jsonify({'error': 'Upload job is not open.'}), 400
    folder = Path(job['folder'])
    _set_job(job_id, status='queued', message='Upload complete')
    thread = threading.Thread(target=_run, args=(job_id, folder, folder), daemon=True)
    thread.start()
    return jsonify({'job': job_id})


@app.get('/api/jobs/<job_id>')
def job_status(job_id):
    if not _valid_job(job_id):
        return jsonify({'error': 'Job not found'}), 404
    with LOCK:
        job = JOBS.get(job_id)
        if not job:
            return jsonify({'error': 'Job not found'}), 404
        return jsonify({
            'id': job_id,
            'status': job.get('status'),
            'message': job.get('message'),
            'log': job.get('log', [])[-40:],
            'result': job.get('result'),
        })


@app.get('/api/jobs/<job_id>/download')
def job_download(job_id):
    if not _valid_job(job_id):
        return jsonify({'error': 'Report is not ready'}), 404
    with LOCK:
        job = JOBS.get(job_id)
    if not job or job.get('status') != 'done':
        return jsonify({'error': 'Report is not ready'}), 404
    report = Path(job['result']['report'])
    return send_file(report, as_attachment=True, download_name=report.name)


def main():
    host = os.environ.get('CA_TOOL_HOST', '0.0.0.0' if os.environ.get('PORT') else '127.0.0.1')
    port = int(os.environ.get('PORT') or os.environ.get('CA_TOOL_PORT', '8765'))
    app.run(host=host, port=port, threaded=True)
