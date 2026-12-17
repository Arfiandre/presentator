'use strict';

const { execFile, spawn } = require('node:child_process');
const { randomBytes } = require('node:crypto');
const { createWriteStream } = require('node:fs');
const { mkdtemp, readdir, readFile, rm } = require('node:fs/promises');
const { createServer } = require('node:http');
const { tmpdir } = require('node:os');
const { basename, dirname, join, resolve } = require('node:path');
const { pipeline } = require('node:stream/promises');
const { pathToFileURL } = require('node:url');
const { promisify } = require('node:util');

const run = promisify(execFile);
const host = '127.0.0.1';
const token = randomBytes(24).toString('hex');
const renderPath = `/render-pptx/${token}`;
const powershell = 'powershell.exe';
const tempRoot = resolve(tmpdir());
const jobPrefix = 'seminar-powerpoint-';
let renderQueue = Promise.resolve();

function sendJson(response, status, data) {
  response.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' });
  response.end(JSON.stringify(data));
}

async function renderPowerPoint(request, response) {
  const folder = await mkdtemp(join(tempRoot, jobPrefix));
  const input = join(folder, 'materi.pptx');
  try {
    await pipeline(request, createWriteStream(input, { flags: 'wx' }));
    const job = renderQueue.then(() => {
      if (response.destroyed) return;
      return run(powershell, [
        '-NoProfile', '-NonInteractive', '-Sta', '-ExecutionPolicy', 'Bypass',
        '-File', join(__dirname, 'render-powerpoint.ps1'), '-DeckPath', input, '-OutputDirectory', folder,
      ], { windowsHide: true });
    });
    renderQueue = job.catch(() => {});
    await job;
    if (response.destroyed) return;

    const slides = (await readdir(folder)).filter((name) => /^slide-\d+\.png$/.test(name)).sort();
    if (!slides.length) throw new Error('PowerPoint exported no slides.');
    const urls = [];
    for (const slide of slides) {
      const image = await readFile(join(folder, slide));
      urls.push(`data:image/png;base64,${image.toString('base64')}`);
    }
    sendJson(response, 200, { slides: urls });
  } finally {
    if (dirname(folder) === tempRoot && basename(folder).startsWith(jobPrefix)) {
      await rm(folder, { recursive: true, force: true, maxRetries: 3, retryDelay: 100 });
    }
  }
}

const server = createServer((request, response) => {
  // Local files use an opaque origin. The unguessable path authorizes the operator tab.
  if (request.headers.host !== `${host}:${server.address().port}` || request.url !== renderPath || request.headers.origin !== 'null') {
    response.writeHead(404).end();
    return;
  }
  response.setHeader('Access-Control-Allow-Origin', 'null');
  response.setHeader('Access-Control-Allow-Methods', 'POST');
  response.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  response.setHeader('Access-Control-Allow-Private-Network', 'true');
  if (request.method === 'OPTIONS') {
    response.writeHead(204).end();
    return;
  }
  if (request.method !== 'POST' || request.headers['content-type'] !== 'application/octet-stream') {
    response.writeHead(415).end();
    return;
  }
  renderPowerPoint(request, response).catch((error) => {
    console.error(error.message);
    if (!response.headersSent && !response.destroyed) {
      sendJson(response, 422, { error: 'PowerPoint gagal merender file ini. Pastikan file PPTX dapat dibuka di Microsoft PowerPoint.' });
    }
  });
});

server.listen(0, host, () => {
  const operator = pathToFileURL(join(__dirname, 'operator.html'));
  operator.hash = `powerpoint=${server.address().port}/${token}`;
  if (process.argv.includes('--no-open')) {
    console.log(operator.href);
    return;
  }

  // Start the same browser Windows normally uses for web links, preserving the file URL and its fragment.
  const openOperator = `
    $choice = Get-ItemProperty -LiteralPath 'HKCU:\\Software\\Microsoft\\Windows\\Shell\\Associations\\UrlAssociations\\https\\UserChoice' -ErrorAction SilentlyContinue
    if ($choice.ProgId) {
      $association = Get-Item -LiteralPath ('Registry::HKEY_CLASSES_ROOT\\' + $choice.ProgId + '\\shell\\open\\command') -ErrorAction SilentlyContinue
      if ($association) {
        $matched = [regex]::Match($association.GetValue(''), '^"([^"]+)"|^([^ ]+)')
        $browser = $matched.Groups[1].Value + $matched.Groups[2].Value
        if ($browser -and (Test-Path -LiteralPath $browser)) {
          Start-Process -FilePath $browser -ArgumentList $env:SEMINAR_OPERATOR_URL
          return
        }
      }
    }
    $browserPaths = @(
      (Join-Path ([Environment]::GetFolderPath('ProgramFiles')) 'Google\\Chrome\\Application\\chrome.exe'),
      (Join-Path ([Environment]::GetFolderPath('ProgramFilesX86')) 'Microsoft\\Edge\\Application\\msedge.exe')
    )
    foreach ($browser in $browserPaths) {
      if (Test-Path -LiteralPath $browser) {
        Start-Process -FilePath $browser -ArgumentList $env:SEMINAR_OPERATOR_URL
        return
      }
    }
    Start-Process -FilePath $env:SEMINAR_OPERATOR_URL
  `;
  const launcher = spawn(powershell, [
    '-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(openOperator, 'utf16le').toString('base64'),
  ], { windowsHide: true, stdio: 'ignore', env: { ...process.env, SEMINAR_OPERATOR_URL: operator.href } });
  launcher.on('error', (error) => console.error(error.message));
});
