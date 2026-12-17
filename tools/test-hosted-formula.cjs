'use strict';

// Run against an explicitly specified hosted test service. The fixture contains
// an actual OMML equation and a table; checking HTTP 200 alone misses lost math.
const assert = require('assert/strict');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

async function main() {
  const origin = process.env.TEXTBOOK_TEST_ORIGIN;
  if (!origin) throw new Error('Укажите TEXTBOOK_TEST_ORIGIN тестируемого сервиса.');
  const file = fs.readFileSync(path.join(__dirname, '..', 'fixtures', 'hosted-formula.docx'));
  const { token } = await (await fetch(`${origin}/api/session`)).json();
  const results = [];
  for (let attempt = 0; attempt < 2; attempt++) {
    const start = Date.now();
    const response = await fetch(`${origin}/api/import?name=hosted-formula.docx`, {
      method: 'POST', headers: { origin, 'x-textbook-token': token }, body: file
    });
    const data = await response.json();
    assert.equal(response.status, 200, JSON.stringify(data));
    assert.equal(data.renderMode, 'original-layout');
    try {
      const pdf = await fetch(origin + data.pdfUrl);
      assert.equal(pdf.status, 200);
      const bytes = Buffer.from(await pdf.arrayBuffer());
      const library = await import('pdfjs-dist/legacy/build/pdf.mjs');
      const parsed = await library.getDocument({ data: new Uint8Array(bytes) }).promise;
      const text = (await (await parsed.getPage(1)).getTextContent()).items.map(item => item.str).join(' ');
      assert.match(text, /E\s*=\s*mc\s*x\s*2/, 'Формула пропала из PDF.');
      assert.match(text, /TABLE_TEST_123/, 'Пропала таблица.');
      await parsed.cleanup();
      results.push({ milliseconds: Date.now() - start, hash: crypto.createHash('sha256').update(bytes).digest('hex') });
    } finally {
      await fetch(`${origin}/api/import/${data.id}`, { method: 'DELETE', headers: { origin, 'x-textbook-token': token } });
    }
  }
  assert.equal(results[0].hash, results[1].hash, 'Повторный импорт вернул другой PDF.');
  console.log(JSON.stringify({ first: results[0].milliseconds, repeat: results[1].milliseconds }));
}
main().catch(error => { console.error(error); process.exitCode = 1; });
