import { readFileSync } from 'node:fs';
import { describe, expect, it, vi } from 'vitest';
import { handlePagesApi } from '../server/pages';
import { ApiError, generateAnswer } from '../server/gemini';
import { onRequest as manifest } from '../functions/manifest.xml';
import { MAX_REQUEST_BYTES } from '../shared/contracts';

const input = { prompt: 'Explain SUM', selection: null, history: [] };
const answer = { message: 'SUM adds numbers.', actions: [] };
const host = 'https://gemini-example.pages.dev';
function chat(body = JSON.stringify(input), headers: Record<string, string> = {}) {
  return new Request(`${host}/api/chat`, { method: 'POST', headers: { 'Content-Type': 'application/json', 'x-gemini-key': 'session-key', ...headers }, body });
}

describe('Cloudflare Pages API', () => {
  it('uses caller keys only, even if the host has a Gemini secret', async () => {
    const env = { GEMINI_MODEL: 'gemini-helium', GEMINI_API_KEY: 'never-publish-this' };
    const config = await handlePagesApi(new Request(`${host}/api/config`), env);
    expect(await config.json()).toEqual({ configured: false, model: 'gemini-helium' });
    expect(config.headers.get('cache-control')).toBe('no-store');
    const generate = vi.fn<typeof generateAnswer>();
    expect((await handlePagesApi(chat(undefined, { 'x-gemini-key': '' }), env, generate)).status).toBe(401);
    expect(generate).not.toHaveBeenCalled();
  });
  it('passes the selected model, validated input, session key and cancellation signal', async () => {
    const generate = vi.fn<typeof generateAnswer>().mockResolvedValue(answer);
    const body = { ...input, model: 'gemini-custom' };
    const request = chat(JSON.stringify(body), { Origin: host });
    const response = await handlePagesApi(request, { GEMINI_MODEL: 'gemini-helium' }, generate);
    expect(response.status).toBe(200);
    expect(await response.json()).toEqual(answer);
    expect(generate).toHaveBeenCalledWith(body, 'session-key', 'gemini-custom', request.signal);
    expect(response.headers.get('cache-control')).toBe('no-store');
  });
  it('rejects cross-origin, invalid content type, JSON and selection without calling Gemini', async () => {
    const generate = vi.fn<typeof generateAnswer>();
    const cases: [Request, number][] = [
      [chat(undefined, { Origin: 'https://other.example' }), 403],
      [chat(undefined, { Origin: 'null' }), 403],
      [chat(undefined, { 'Content-Type': 'text/plain' }), 415],
      [chat('{invalid'), 400],
      [chat(JSON.stringify({ ...input, prompt: '' })), 400],
      [chat(undefined, { 'x-gemini-key': 'x'.repeat(257) }), 400],
    ];
    for (const [request, status] of cases) {
      expect((await handlePagesApi(request, {}, generate)).status).toBe(status);
    }
    expect(generate).not.toHaveBeenCalled();
  });
  it('limits actual body bytes even without Content-Length or with multibyte text', async () => {
    const generate = vi.fn<typeof generateAnswer>();
    const response = await handlePagesApi(chat(JSON.stringify({ ...input, prompt: '💡'.repeat(MAX_REQUEST_BYTES / 4 + 1) })), {}, generate);
    expect(response.status).toBe(413);
    expect((await handlePagesApi(chat(undefined, { 'Content-Length': String(MAX_REQUEST_BYTES + 1) }), {}, generate)).status).toBe(413);
    expect(generate).not.toHaveBeenCalled();
  });
  it('keeps methods and unknown API paths from falling through to HTML', async () => {
    const wrongMethod = await handlePagesApi(new Request(`${host}/api/chat`));
    expect(wrongMethod.status).toBe(405);
    expect(wrongMethod.headers.get('allow')).toBe('POST');
    const missing = await handlePagesApi(new Request(`${host}/api/missing`));
    expect(missing.status).toBe(404);
    expect(await missing.json()).toEqual({ error: 'Unknown API endpoint.' });
  });
  it('preserves Gemini errors and hides unexpected error details', async () => {
    const generate = vi.fn<typeof generateAnswer>().mockRejectedValueOnce(new ApiError(429, 'Quota reached.')).mockRejectedValueOnce(new Error('session-key private content'));
    const quota = await handlePagesApi(chat(), {}, generate);
    expect(quota.status).toBe(429);
    expect(await quota.json()).toEqual({ error: 'Quota reached.' });
    const failure = await handlePagesApi(chat(), {}, generate);
    expect(failure.status).toBe(500);
    expect(await failure.text()).not.toContain('private content');
  });
});

describe('Hosted Excel manifest', () => {
  const template = readFileSync(new URL('../manifest.xml', import.meta.url), 'utf8');
  it.each([host, 'https://excel.example.com'])('replaces every local URL with %s', async (origin) => {
    const fetch = vi.fn().mockResolvedValue(new Response(template));
    const response = await manifest({ request: new Request(`${origin}/manifest.xml`), env: { ASSETS: { fetch } } });
    const text = await response.text();
    expect(response.status).toBe(200);
    expect(response.headers.get('content-type')).toContain('application/xml');
    expect(response.headers.get('content-disposition')).toContain('manifest.xml');
    expect(text).not.toContain('localhost');
    expect(text).toContain(`${origin}/?host=excel`);
    expect(text).toContain(`${origin}/icons/icon-32.png`);
    expect(text).toContain(`<AppDomain>${origin}</AppDomain>`);
    expect(fetch.mock.calls[0][0].url).toBe(`${origin}/manifest.xml`);
  });
  it('supports HEAD without accidentally returning the unmodified static manifest', async () => {
    const fetch = vi.fn().mockResolvedValue(new Response(template));
    const response = await manifest({ request: new Request(`${host}/manifest.xml`, { method: 'HEAD' }), env: { ASSETS: { fetch } } });
    expect(await response.text()).toBe('');
    expect(response.headers.get('content-disposition')).toContain('manifest.xml');
    expect(fetch.mock.calls[0][0].method).toBe('GET');
  });
  it('reports a missing build template instead of downloading the SPA HTML', async () => {
    const response = await manifest({ request: new Request(`${host}/manifest.xml`), env: { ASSETS: { fetch: async () => new Response('<html>Preview</html>') } } });
    expect(response.status).toBe(500);
    expect(await response.text()).toContain('build:pages');
  });
});
