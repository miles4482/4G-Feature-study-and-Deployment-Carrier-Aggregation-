const CHUNK = 8 * 1024 * 1024;
const folderForm = document.getElementById('folder-form');
const statusCard = document.getElementById('status-card');
const statusText = document.getElementById('status-text');
const logList = document.getElementById('log');
const resultBox = document.getElementById('result');
const resultPath = document.getElementById('result-path');
const download = document.getElementById('download');
const fileInput = document.getElementById('files');
const fileList = document.getElementById('file-list');
const drop = document.getElementById('drop');
const uploadButton = document.getElementById('upload');
let chosen = [];

function showStatus() {
  statusCard.hidden = false;
  resultBox.hidden = true;
}

function renderLog(lines) {
  logList.innerHTML = '';
  for (const line of lines || []) {
    const item = document.createElement('li');
    item.textContent = line;
    logList.appendChild(item);
  }
}

async function poll(job) {
  showStatus();
  while (true) {
    const response = await fetch('/api/jobs/' + job);
    const data = await response.json();
    statusText.textContent = data.message || data.status;
    statusText.className = data.status === 'failed' ? 'error' : '';
    renderLog(data.log);
    if (data.status === 'done') {
      resultBox.hidden = false;
      resultPath.textContent = 'Report written in the same folder: ' + data.result.report;
      download.href = '/api/jobs/' + job + '/download';
      return;
    }
    if (data.status === 'failed') return;
    await new Promise((resolve) => setTimeout(resolve, 1000));
  }
}

folderForm.addEventListener('submit', async (event) => {
  event.preventDefault();
  const folder = document.getElementById('folder').value.trim();
  const response = await fetch('/api/folder', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({folder}),
  });
  const data = await response.json();
  if (!response.ok) {
    showStatus();
    statusText.textContent = data.error || 'Could not start';
    statusText.className = 'error';
    return;
  }
  poll(data.job);
});

function setFiles(list) {
  chosen = Array.from(list);
  fileList.innerHTML = '';
  for (const file of chosen) {
    const item = document.createElement('li');
    item.textContent = file.name + ' (' + file.size.toLocaleString() + ' bytes)';
    fileList.appendChild(item);
  }
}

fileInput.addEventListener('change', () => setFiles(fileInput.files));
drop.addEventListener('click', () => fileInput.click());
drop.addEventListener('dragover', (event) => {
  event.preventDefault();
  drop.classList.add('active');
});
drop.addEventListener('dragleave', () => drop.classList.remove('active'));
drop.addEventListener('drop', (event) => {
  event.preventDefault();
  drop.classList.remove('active');
  setFiles(event.dataTransfer.files);
});

async function sendFile(job, file) {
  const total = Math.max(1, Math.ceil(file.size / CHUNK));
  for (let index = 0; index < total; index += 1) {
    const blob = file.slice(index * CHUNK, (index + 1) * CHUNK);
    const response = await fetch('/api/upload/chunk', {
      method: 'POST',
      headers: {
        'X-Job-Id': job,
        'X-File-Name': file.name,
        'X-Chunk-Index': String(index),
        'X-Chunk-Count': String(total),
      },
      body: blob,
    });
    if (!response.ok) {
      const data = await response.json();
      throw new Error(data.error || 'Upload failed');
    }
  }
  const finish = await fetch('/api/upload/finish-file', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({job, name: file.name}),
  });
  if (!finish.ok) {
    const data = await finish.json();
    throw new Error(data.error || 'Could not finish file');
  }
}

uploadButton.addEventListener('click', async () => {
  if (!chosen.length) {
    showStatus();
    statusText.textContent = 'Choose at least one file.';
    statusText.className = 'error';
    return;
  }
  uploadButton.disabled = true;
  try {
    showStatus();
    statusText.textContent = 'Uploading';
    const start = await fetch('/api/upload/start', {method: 'POST'});
    const opened = await start.json();
    for (const file of chosen) {
      statusText.textContent = 'Uploading ' + file.name;
      await sendFile(opened.job, file);
    }
    const finish = await fetch('/api/upload/finish', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({job: opened.job}),
    });
    const data = await finish.json();
    if (!finish.ok) throw new Error(data.error || 'Could not start report');
    await poll(data.job);
  } catch (error) {
    statusText.textContent = error.message;
    statusText.className = 'error';
  } finally {
    uploadButton.disabled = false;
  }
});
