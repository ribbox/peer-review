import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const { handleDownload } = require('../../../server/web-handlers.js');

export const runtime = 'nodejs';

export async function GET(request) {
  return handleDownload(request);
}
