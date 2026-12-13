const http = require('http');
const { execFile, execSync } = require('child_process');
const fs = require('fs');
const os = require('os');
const path = require('path');
const crypto = require('crypto');

const PORT = parseInt(process.env.PORT, 10) || 7821;
const HOST = process.env.HOST || '0.0.0.0';
const MAX_BODY_BYTES = 10 * 1024 * 1024; // 10 MB

// ── Find pandoc — exhaustive search ────────────────────────────────────────
function findPandoc() {
  const isWin = process.platform === 'win32';
  const home = os.homedir();

  const candidates = [
    isWin ? 'pandoc.exe' : 'pandoc',
    // Windows install locations
    path.join(home, 'AppData', 'Local', 'Pandoc', 'pandoc.exe'),
    'C:\\Program Files\\Pandoc\\pandoc.exe',
    'C:\\Program Files (x86)\\Pandoc\\pandoc.exe',
    path.join(home, 'AppData', 'Local', 'Programs', 'Pandoc', 'pandoc.exe'),
    path.join(home, 'AppData', 'Roaming', 'Pandoc', 'pandoc.exe'),
    'C:\\ProgramData\\chocolatey\\bin\\pandoc.exe',
    'C:\\tools\\pandoc\\pandoc.exe',
    // Mac / Linux
    '/usr/local/bin/pandoc',
    '/opt/homebrew/bin/pandoc',
    '/usr/bin/pandoc',
    '/snap/bin/pandoc',
    '/home/linuxbrew/.linuxbrew/bin/pandoc',
    path.join(home, '.local', 'bin', 'pandoc'),
  ];

  for (const p of candidates) {
    try {
      execSync(`"${p}" --version`, { stdio: 'ignore', timeout: 3000 });
      return p;
    } catch (_) {}
  }

  if (isWin) {
    try {
      const found = execSync('where pandoc', { encoding: 'utf8', timeout: 5000 }).trim().split(/\r?\n/)[0].trim();
      if (found) {
        execSync(`"${found}" --version`, { stdio: 'ignore', timeout: 3000 });
        return found;
      }
    } catch (_) {}

    try {
      const reg = execSync(
        'reg query "HKLM\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\pandoc.exe" /ve',
        { encoding: 'utf8', timeout: 5000 }
      );
      const match = reg.match(/REG_SZ\s+(.+)/);
      if (match) {
        const regPath = match[1].trim();
        execSync(`"${regPath}" --version`, { stdio: 'ignore', timeout: 3000 });
        return regPath;
      }
    } catch (_) {}
  }

  return null;
}

const PANDOC = findPandoc();
console.log('\n' + (PANDOC ? `✅ Pandoc found: ${PANDOC}` : '❌ Pandoc not found') + '\n');

function sendJson(res, status, data) {
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8' });
  res.end(JSON.stringify(data));
}

function readBody(req, maxBytes) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let total = 0;
    let aborted = false;

    req.on('data', (chunk) => {
      if (aborted) return;
      total += chunk.length;
      if (total > maxBytes) {
        aborted = true;
        const err = new Error('Payload too large');
        err.statusCode = 413;
        reject(err);
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      if (!aborted) resolve(Buffer.concat(chunks).toString('utf8'));
    });
    req.on('error', (err) => {
      if (!aborted) reject(err);
    });
  });
}

function sanitizeFilename(name) {
  const base = String(name || 'ai-output')
    .replace(/\.docx$/i, '')
    .replace(/[^a-zA-Z0-9_\-\u0600-\u06FF ]+/g, '_')
    .trim()
    .slice(0, 80);
  return (base || 'ai-output') + '.docx';
}

// ── HTTP server ─────────────────────────────────────────────────────────────
const server = http.createServer(async (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  if (req.method === 'OPTIONS') { res.writeHead(204); res.end(); return; }

  const pathname = new URL(req.url, 'http://localhost').pathname;

  // ── Serve UI ──
  if (req.method === 'GET' && pathname === '/') {
    try {
      const html = fs.readFileSync(path.join(__dirname, 'index.html'));
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
      res.end(html);
    } catch (e) {
      sendJson(res, 500, { error: 'Failed to load index.html' });
    }
    return;
  }

  // ── Status ──
  if (req.method === 'GET' && pathname === '/status') {
    sendJson(res, PANDOC ? 200 : 503, { ok: !!PANDOC, pandoc: PANDOC || null });
    return;
  }

  // ── Diagnose ──
  if (req.method === 'GET' && pathname === '/diagnose') {
    const report = {
      platform: process.platform,
      node: process.version,
      PATH: process.env.PATH,
      pandocFound: PANDOC,
      checks: {},
    };

    const toCheck = [
      'pandoc', 'pandoc.exe',
      'C:\\Program Files\\Pandoc\\pandoc.exe',
      path.join(os.homedir(), 'AppData', 'Local', 'Pandoc', 'pandoc.exe'),
      '/usr/bin/pandoc', '/usr/local/bin/pandoc', '/opt/homebrew/bin/pandoc',
    ];

    for (const p of toCheck) {
      const exists = fs.existsSync(p);
      let runs = false;
      try { execSync(`"${p}" --version`, { stdio: 'ignore', timeout: 2000 }); runs = true; } catch (_) {}
      report.checks[p] = { exists, runs };
    }

    try {
      report.whereResult = execSync(
        process.platform === 'win32' ? 'where pandoc' : 'which pandoc',
        { encoding: 'utf8', timeout: 3000 }
      ).trim();
    } catch (e) { report.whereResult = 'not found: ' + e.message; }

    res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
    res.end(JSON.stringify(report, null, 2));
    return;
  }

  // ── Convert ──
  if (req.method === 'POST' && pathname === '/convert') {
    if (!PANDOC) {
      sendJson(res, 503, {
        error: `Pandoc not found. Open http://127.0.0.1:${PORT}/diagnose in your browser to see the full diagnosis.`,
      });
      return;
    }

    let rawBody;
    try {
      rawBody = await readBody(req, MAX_BODY_BYTES);
    } catch (err) {
      sendJson(res, err.statusCode || 400, { error: err.message });
      return;
    }

    let payload;
    try {
      payload = JSON.parse(rawBody);
    } catch (_) {
      sendJson(res, 400, { error: 'Invalid JSON payload' });
      return;
    }

    const markdown = typeof payload.markdown === 'string' ? payload.markdown : '';
    if (!markdown.trim()) {
      sendJson(res, 400, { error: 'Empty input' });
      return;
    }

    const direction = ['ltr', 'rtl', 'auto'].includes(payload.direction) ? payload.direction : 'ltr';
    const includeToc = Boolean(payload.toc);
    const outFilename = sanitizeFilename(payload.filename);

    const id = crypto.randomBytes(8).toString('hex');
    const inFile = path.join(os.tmpdir(), `cv_in_${id}.md`);
    const outFile = path.join(os.tmpdir(), `cv_out_${id}.docx`);
    const refDoc = path.join(__dirname, 'reference.docx');

    try {
      fs.writeFileSync(inFile, normalizeMath(markdown), 'utf8');

      const args = [
        inFile, '-o', outFile,
        '--from', 'markdown+tex_math_dollars+tex_math_single_backslash',
        '--to', 'docx',
      ];
      if (direction === 'ltr') {
        args.push('--metadata', 'lang=en-US');
      } else if (direction === 'rtl') {
        args.push('--metadata', 'lang=ar', '--metadata', 'dir=rtl');
      }
      if (includeToc) args.push('--toc');
      if (fs.existsSync(refDoc)) args.push('--reference-doc', refDoc);

      await new Promise((resolve, reject) => {
        execFile(PANDOC, args, { timeout: 30000 }, (err, _out, stderr) => {
          if (err) reject(new Error('Pandoc error: ' + (stderr || err.message)));
          else resolve();
        });
      });

      if (direction === 'ltr' || direction === 'rtl') {
        injectDirection(outFile, direction);
      }

      const docx = fs.readFileSync(outFile);
      const asciiFallback = outFilename.replace(/[^\x20-\x7E]/g, '_') || 'ai-output.docx';
      res.writeHead(200, {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        'Content-Disposition': `attachment; filename="${asciiFallback}"; filename*=UTF-8''${encodeURIComponent(outFilename)}`,
        'Content-Length': docx.length,
      });
      res.end(docx);
    } catch (err) {
      sendJson(res, 500, { error: err.message || 'Conversion failed' });
    } finally {
      fs.unlink(inFile, () => {});
      fs.unlink(outFile, () => {});
    }
    return;
  }

  sendJson(res, 404, { error: 'Not found' });
});

// ── Post-process docx: inject bidi=0/1 to force paragraph direction ────────
function injectDirection(docxPath, direction) {
  const script = path.join(__dirname, 'inject_ltr.py');
  if (!fs.existsSync(script)) return;
  const pyExe = process.platform === 'win32' ? 'python' : 'python3';
  try {
    execFileSyncSafe(pyExe, [script, docxPath, direction]);
  } catch (e) {
    try {
      execFileSyncSafe('python3', [script, docxPath, direction]);
    } catch (_) {
      console.warn('injectDirection skipped:', e.message);
    }
  }
}

function execFileSyncSafe(cmd, args) {
  const { execFileSync } = require('child_process');
  execFileSync(cmd, args, { timeout: 10000, stdio: 'ignore' });
}

function normalizeMath(text) {
  // Normalize CRLF -> LF so multiline regexes work on Windows inputs
  text = text.replace(/\r\n?/g, '\n');

  // Protect fenced code blocks so brackets inside code aren't converted to math
  const codeBlocks = [];
  text = text.replace(/^(```|~~~)[^\n]*\n[\s\S]*?\n\1[ \t]*$/gm, (m) => {
    codeBlocks.push(m);
    return `\x00CODEBLOCK_${codeBlocks.length - 1}\x00`;
  });

  // Multiline [ \n ... \n ] blocks -> $$ ... $$
  text = text.replace(/^[ \t]*\[\s*\n([\s\S]*?)\n[ \t]*\][ \t]*$/gm,
    (_, e) => `$$\n${e.trim()}\n$$`);

  // Single-line [ ... ] math blocks -> $$ ... $$
  text = text.replace(/^[ \t]*\[[ \t]*([^\]\n]{1,400})[ \t]*\][ \t]*$/gm, (_, e) => {
    const inner = e.trim();
    if (inner && !inner.startsWith('http') && isMath(inner)) return `$$${inner}$$`;
    return `[${e}]`;
  });

  // Restore fenced code blocks
  text = text.replace(/\x00CODEBLOCK_(\d+)\x00/g, (_, idx) => codeBlocks[+idx]);
  return text;
}

function isMath(s) {
  return /[\\^_{}]|\\[a-zA-Z]|\b(frac|sum|int|lim|sqrt|begin|vec|cdot|times|alpha|beta|gamma|sigma|nabla|partial|infty|approx|leq|geq|neq|matrix|pmatrix|bmatrix)\b/.test(s)
    || /[+\-=×÷*\/<>≤≥≠]/.test(s);
}

server.listen(PORT, HOST, () => {
  console.log(`🚀 Server: http://127.0.0.1:${PORT}`);
  console.log(`🔍 Diagnose: http://127.0.0.1:${PORT}/diagnose\n`);
});
