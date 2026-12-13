import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const { handleReviewsList } = require('../../../server/web-handlers.js');

export const runtime = 'nodejs';

export async function GET(request) {
  return handleReviewsList(request);
}
