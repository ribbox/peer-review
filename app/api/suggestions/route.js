import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const { handleSuggestions } = require('../../../server/web-handlers.js');

export const runtime = 'nodejs';

export async function POST(request) {
  return handleSuggestions(request);
}
