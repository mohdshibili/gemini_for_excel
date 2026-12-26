import { DEFAULT_MODEL, MAX_REQUEST_BYTES, requestSchema } from '../shared/contracts';
import { ApiError, generateAnswer } from './gemini';

export interface PagesEnv { GEMINI_MODEL?: string }

const json = (body: unknown, status = 200, headers: Record<string, string> = {}) => Response.json(body, {
  status, headers: { 'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff', ...headers },
});

async function readJson(request: Request): Promise<unknown> {
  if (Number(request.headers.get('content-length')) > MAX_REQUEST_BYTES) {
    throw new ApiError(413, 'The sheet data and chat exceed 2 MB. Choose Selection to share fewer cells, or start a new conversation.');
  }
  const reader = request.body?.getReader();
  if (!reader) throw new ApiError(400, 'Invalid JSON request.');
  const chunks: Uint8Array[] = [];
  let length = 0;
  try {
    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      length += value.byteLength;
      if (length > MAX_REQUEST_BYTES) {
        await reader.cancel();
        throw new ApiError(413, 'The sheet data and chat exceed 2 MB. Choose Selection to share fewer cells, or start a new conversation.');
      }
      chunks.push(value);
    }
  } finally { reader.releaseLock(); }
  const bytes = new Uint8Array(length);
  let offset = 0;
  for (const chunk of chunks) { bytes.set(chunk, offset); offset += chunk.byteLength; }
  try { return JSON.parse(new TextDecoder().decode(bytes)); }
  catch { throw new ApiError(400, 'Invalid JSON request.'); }
}

// Web-standard API handler: shared Gemini validation, no Express or Node runtime required.
// Public Pages deployments use only the caller's key, never a shared environment key.
export async function handlePagesApi(request: Request, env: PagesEnv = {}, generate = generateAnswer): Promise<Response> {
  const url = new URL(request.url);
  if (url.pathname === '/api/config') {
    if (request.method !== 'GET') return json({ error: 'Method not allowed.' }, 405, { Allow: 'GET' });
    return json({ configured: false, model: env.GEMINI_MODEL || DEFAULT_MODEL });
  }
  if (url.pathname !== '/api/chat') return json({ error: 'Unknown API endpoint.' }, 404);
  if (request.method !== 'POST') return json({ error: 'Method not allowed.' }, 405, { Allow: 'POST' });
  const origin = request.headers.get('origin');
  if (origin && origin !== url.origin) return json({ error: 'Requests must come from this add-in.' }, 403);
  if (request.headers.get('content-type')?.split(';')[0].trim().toLowerCase() !== 'application/json') {
    return json({ error: 'JSON request required.' }, 415);
  }
  const apiKey = request.headers.get('x-gemini-key')?.trim();
  if (!apiKey) return json({ error: 'Add your Gemini API key in Settings to get started.' }, 401);
  if (apiKey.length > 256 || /[\r\n]/.test(apiKey)) return json({ error: 'Invalid API key.' }, 400);
  try {
    const parsed = requestSchema.safeParse(await readJson(request));
    if (!parsed.success) return json({ error: 'Check your prompt and context: Whole sheet supports 20,000 cells; Selection supports 2,000.' }, 400);
    return json(await generate(parsed.data, apiKey, parsed.data.model || env.GEMINI_MODEL || DEFAULT_MODEL, request.signal));
  } catch (error) {
    return json({ error: error instanceof ApiError ? error.message : 'Something went wrong. Please try again.' }, error instanceof ApiError ? error.status : 500);
  }
}
