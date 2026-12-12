import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const { handleRowOks } = require('../../../server/web-handlers.js');

export const runtime = 'nodejs';

export async function POST(request) {
  return handleRowOks(request);
}
