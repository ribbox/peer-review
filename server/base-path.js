'use strict';

/**
 * Public URL prefix when the app is reverse-proxied under a subpath
 * (e.g. Caddy `handle_path /peer*` → PEER_REVIEW_BASE_PATH=/peer).
 *
 * Returns '' for root deploys, or a path like '/peer' (leading slash, no trailing slash).
 */
function normalizeBasePath(raw) {
  if (raw == null) return '';
  let p = String(raw).trim();
  if (!p || p === '/') return '';
  if (p.includes('://') || p.includes('\\') || p.includes('..')) return '';
  if (!p.startsWith('/')) p = `/${p}`;
  p = p.replace(/\/{2,}/g, '/').replace(/\/+$/, '');
  if (!p || p === '/') return '';
  return p;
}

function basePathFromEnv(env = process.env) {
  return normalizeBasePath(env.PEER_REVIEW_BASE_PATH);
}

/**
 * Inject <base href> + window.__PEER_REVIEW_BASE__ into index.html when a
 * public subpath is configured (e.g. /peer behind Caddy handle_path).
 *
 * When BASE_PATH is unset, leave HTML unchanged so relative URLs resolve from
 * the page URL (e.g. /peer/styles.css). Injecting <base href="/"> would break
 * subpath proxies that forgot to set PEER_REVIEW_BASE_PATH.
 */
function applyBasePathToHtml(html, basePath) {
  const base = normalizeBasePath(basePath);
  if (!base) return html;

  const safeJson = JSON.stringify(base);
  const snippet = `<base href="${base}/" />\n    <script>window.__PEER_REVIEW_BASE__=${safeJson};</script>`;
  if (/<base\s/i.test(html)) {
    let next = html.replace(
      /<base\s[^>]*>/i,
      `<base href="${base}/" />`
    );
    if (/window\.__PEER_REVIEW_BASE__/i.test(next)) {
      next = next.replace(
        /<script>\s*window\.__PEER_REVIEW_BASE__\s*=\s*[^;]+;\s*<\/script>/i,
        `<script>window.__PEER_REVIEW_BASE__=${safeJson};</script>`
      );
    } else if (/<head[^>]*>/i.test(next)) {
      next = next.replace(
        /<head([^>]*)>/i,
        `<head$1>\n    <script>window.__PEER_REVIEW_BASE__=${safeJson};</script>`
      );
    }
    return next;
  }
  if (/<head[^>]*>/i.test(html)) {
    return html.replace(/<head([^>]*)>/i, `<head$1>\n    ${snippet}`);
  }
  return `${snippet}\n${html}`;
}

module.exports = {
  normalizeBasePath,
  basePathFromEnv,
  applyBasePathToHtml,
};
