'use strict';

/**
 * Smoke-test concurrent reviews via the running self-host API.
 * Expects PEER_REVIEW_SELF_HOST server on PORT (default 3847).
 */
const assert = require('assert');
const fs = require('fs');
const path = require('path');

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

function multipart(filePath, filename) {
  const boundary = '----peerreview' + Date.now();
  const bytes = fs.readFileSync(filePath);
  const head = Buffer.from(
    `--${boundary}\r\nContent-Disposition: form-data; name="file"; filename="${filename}"\r\nContent-Type: application/octet-stream\r\n\r\n`
  );
  const tail = Buffer.from(`\r\n--${boundary}--\r\n`);
  return {
    body: Buffer.concat([head, bytes, tail]),
    contentType: `multipart/form-data; boundary=${boundary}`,
  };
}

async function run() {
  const list0 = await json(await fetch(`${base}/api/reviews`));
  assert.ok(Array.isArray(list0.reviews));

  const xlsx = path.join(__dirname, '..', 'sample', 'sample-review.xlsx');
  const docx = path.join(__dirname, '..', 'sample', 'sample-review.docx');
  // Prefer committed docx; xlsx may be generated.
  assert.ok(fs.existsSync(docx), 'sample-review.docx missing');

  const up1 = multipart(docx, 'policy-a.docx');
  const a = await json(
    await fetch(`${base}/api/upload`, {
      method: 'POST',
      headers: { 'Content-Type': up1.contentType },
      body: up1.body,
    })
  );
  assert.ok(a.reviewId, 'upload should return reviewId');
  assert.equal(a.kind, 'word');
  assert.ok(a.hasDocument);

  let up2;
  if (fs.existsSync(xlsx)) {
    up2 = multipart(xlsx, 'budget-b.xlsx');
  } else {
    up2 = multipart(docx, 'policy-b.docx');
  }
  const b = await json(
    await fetch(`${base}/api/upload`, {
      method: 'POST',
      headers: { 'Content-Type': up2.contentType },
      body: up2.body,
    })
  );
  assert.ok(b.reviewId);
  assert.notEqual(a.reviewId, b.reviewId, 'each upload is a separate review');

  const list = await json(await fetch(`${base}/api/reviews`));
  const ids = new Set(list.reviews.map((r) => r.id));
  assert.ok(ids.has(a.reviewId) && ids.has(b.reviewId));

  await json(
    await fetch(`${base}/api/comments`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        author: 'Alex',
        reviewId: a.reviewId,
        sheet: 'Document',
        scope: 'row',
        row: 1,
        category: 'cmt',
        text: 'Only on A',
      }),
    })
  );

  const docA = await json(
    await fetch(`${base}/api/document?reviewId=${a.reviewId}`)
  );
  const docB = await json(
    await fetch(`${base}/api/document?reviewId=${b.reviewId}`)
  );
  assert.ok((docA.comments || []).some((c) => c.text === 'Only on A'));
  assert.ok(!(docB.comments || []).some((c) => c.text === 'Only on A'));

  console.log('multi-review api tests ok', {
    a: a.reviewId,
    b: b.reviewId,
    total: list.reviews.length,
  });
}

run().catch((err) => {
  console.error(err);
  process.exit(1);
});
