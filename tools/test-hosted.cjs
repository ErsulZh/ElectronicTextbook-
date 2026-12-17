'use strict';
const assert = require('assert/strict');
const { spawn } = require('child_process');

async function main() {
  const child = spawn(process.execPath, ['server.js'], {
    env: { ...process.env, PORT: '0', TEXTBOOK_HOSTED: '1', TEXTBOOK_PUBLIC_ORIGIN: 'https://reader.example', TEXTBOOK_NO_BROWSER: '1' },
    stdio: ['ignore', 'pipe', 'pipe']
  });
  let output = '';
  try {
    const port = await new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error(`Server did not start: ${output}`)), 10000);
      child.stdout.on('data', chunk => {
        output += chunk;
        const match = /http:\/\/127\.0\.0\.1:(\d+)/.exec(output);
        if (match) { clearTimeout(timer); resolve(match[1]); }
      });
      child.stderr.on('data', chunk => { output += chunk; });
      child.on('error', reject);
      child.on('exit', code => reject(new Error(`Server exited: ${code} ${output}`)));
    });
    const base = `http://127.0.0.1:${port}`;
    assert.equal((await fetch(base)).status, 200);
    const { token } = await (await fetch(`${base}/api/session`)).json();
    const upload = origin => fetch(`${base}/api/import?name=test.pdf`, {
      method: 'POST', headers: { origin, 'x-textbook-token': token }, body: Buffer.from('%PDF-1.4\n%%EOF')
    });
    assert.equal((await upload('https://foreign.example')).status, 403);
    const response = await upload('https://reader.example');
    assert.equal(response.status, 200);
    const imported = await response.json();
    assert.equal((await fetch(base + imported.pdfUrl)).status, 200);
    assert.equal((await fetch(`${base}/api/import/${imported.id}`, { method: 'DELETE', headers: { origin: 'https://reader.example', 'x-textbook-token': token } })).status, 200);
    assert.equal((await fetch(base + imported.pdfUrl)).status, 404);
    console.log('Hosted HTTP checks passed.');
  } finally { child.kill('SIGINT'); }
}
main().catch(error => { console.error(error); process.exitCode = 1; });
