'use strict';

/**
 * Smoke-test multi-reviewer row OK via the running self-host API.
 * Starts nothing — expects PEER_REVIEW_SELF_HOST server on PORT (default 3847).
 */
const assert = require('assert');

const PORT = Number(process.env.PORT) || 3847;
const base = `http://127.0.0.1:${PORT}`;

async function json(res) {
  const body = await res.json();
  if (!res.ok) {
    const err = new Error(body.error || `HTTP ${res.status}`);
    err.status = res.status;
    err.body = body;
    throw err;
  }
  return body;
}

async function run() {
  const doc = await json(await fetch(`${base}/api/document`));
  assert.ok(doc.hasDocument, 'sample document should be seeded');
  assert.ok(doc.reviewId, 'document should include reviewId');
  const reviewId = doc.reviewId;
  const sheet = doc.sheets[0].name;
  const row = doc.sheets[0].rows[0].rowIndex;
  const q = `reviewId=${encodeURIComponent(reviewId)}`;

  await json(
    await fetch(`${base}/api/oks`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ author: 'Alex Chen', sheet, row, ok: true, reviewId }),
    })
  );
  await json(
    await fetch(`${base}/api/oks`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ author: 'Sam Rivera', sheet, row, ok: true, reviewId }),
    })
  );

  const after = await json(await fetch(`${base}/api/document?${q}`));
  const oks = (after.rowOks || []).filter((o) => o.sheet === sheet && o.row === row);
  const names = new Set(oks.map((o) => o.author));
  assert.ok(names.has('Alex Chen') && names.has('Sam Rivera'), names);

  await json(
    await fetch(`${base}/api/oks`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ author: 'Alex Chen', sheet, row, ok: false, reviewId }),
    })
  );
  const cleared = await json(await fetch(`${base}/api/document?${q}`));
  const left = (cleared.rowOks || []).filter((o) => o.sheet === sheet && o.row === row);
  assert.strictEqual(left.length, 1);
  assert.strictEqual(left[0].author, 'Sam Rivera');

  // cleanup Sam
  await json(
    await fetch(`${base}/api/oks`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ author: 'Sam Rivera', sheet, row, ok: false, reviewId }),
    })
  );

  console.log('row-ok api tests ok');
}

run().catch((err) => {
  console.error(err);
  process.exit(1);
});
