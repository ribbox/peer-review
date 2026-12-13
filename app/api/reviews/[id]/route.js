import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const { handleReviewDelete } = require('../../../../server/web-handlers.js');

export const runtime = 'nodejs';

export async function DELETE(request, context) {
  const params = context && context.params ? await context.params : {};
  return handleReviewDelete(request, params.id);
}
