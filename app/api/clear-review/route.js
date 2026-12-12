import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const { handleClearReview } = require('../../../server/web-handlers.js');

export const runtime = 'nodejs';

export async function POST(request) {
  return handleClearReview(request);
}
