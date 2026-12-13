import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const { handleWordMedia } = require('../../../../server/web-handlers.js');

export const runtime = 'nodejs';

export async function GET(request, context) {
  const params = await context.params;
  return handleWordMedia(request, params?.id);
}
