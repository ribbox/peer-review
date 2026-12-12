import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const { handleExport } = require('../../../server/web-handlers.js');

export const runtime = 'nodejs';

export async function GET(request) {
  return handleExport(request);
}
