'use strict';

const assert = require('assert');
const {
  normalizeBasePath,
  applyBasePathToHtml,
} = require('../server/base-path');

assert.strictEqual(normalizeBasePath(undefined), '');
assert.strictEqual(normalizeBasePath(''), '');
assert.strictEqual(normalizeBasePath('/'), '');
assert.strictEqual(normalizeBasePath('peer'), '/peer');
assert.strictEqual(normalizeBasePath('/peer'), '/peer');
assert.strictEqual(normalizeBasePath('/peer/'), '/peer');
assert.strictEqual(normalizeBasePath('/peer/review/'), '/peer/review');
assert.strictEqual(normalizeBasePath('http://evil'), '');
assert.strictEqual(normalizeBasePath('../x'), '');

const html = `<!DOCTYPE html>
<html><head>
    <title>t</title>
  </head><body></body></html>`;

const out = applyBasePathToHtml(html, '/peer');
assert.ok(out.includes('<base href="/peer/" />'), out);
assert.ok(out.includes('window.__PEER_REVIEW_BASE__="/peer"'), out);

const root = applyBasePathToHtml(html, '');
assert.strictEqual(root, html, 'unset BASE_PATH must not inject <base href="/">');
assert.ok(!root.includes('<base '), root);
assert.ok(!root.includes('__PEER_REVIEW_BASE__'), root);

const already = applyBasePathToHtml(
  `<!DOCTYPE html><html><head>\n    <base href="/old/" />\n    <title>t</title>\n  </head><body></body></html>`,
  '/peer'
);
assert.ok(already.includes('<base href="/peer/" />'), already);
assert.ok(already.includes('window.__PEER_REVIEW_BASE__="/peer"'), already);
assert.ok(!already.includes('/old/'), already);

console.log('base-path tests ok');
