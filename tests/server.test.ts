import { describe, expect, it, vi } from 'vitest';
import request from 'supertest';
import { createApp } from '../server/app';
import { ApiError, generateAnswer } from '../server/gemini';
import { handlePagesApi } from '../server/pages';

const input = { prompt: 'Explain this formula', selection: null, history: [] };
const answer = { message: 'SUM adds numbers.', actions: [] };
describe('Gemini proxy', () => {
  it('never exposes server keys and requires a key for chat', async () => {
    const config = await request(createApp({ apiKey: 'secret' })).get('/api/config');
    expect(config.body.configured).toBe(true);
    expect(JSON.stringify(config.body)).not.toContain('secret');
    expect((await request(createApp()).post('/api/chat').send(input)).status).toBe(401);
  });
  it('accepts a session key, configured model and valid request', async () => {
    const generate = vi.fn<typeof generateAnswer>().mockResolvedValue(answer);
    const response = await request(createApp({ apiKey: 'server-key', model: 'gemini-helium', generate })).post('/api/chat').set('x-gemini-key', 'session-key').send(input);
    expect(response.status).toBe(200);
    expect(response.body).toEqual(answer);
    expect(generate).toHaveBeenCalledWith(input, 'session-key', 'gemini-helium', expect.any(AbortSignal));
  });
  it('rejects cross-origin and malformed requests before generation', async () => {
    const generate = vi.fn<typeof generateAnswer>();
    const app = createApp({ apiKey: 'key', generate });
    expect((await request(app).post('/api/chat').set('Origin', 'https://other.example').send(input)).status).toBe(403);
    expect((await request(app).post('/api/chat').send({ ...input, prompt: '' })).status).toBe(400);
    expect((await request(app).post('/api/chat').send('bad')).status).toBe(415);
    expect(generate).not.toHaveBeenCalled();
  });
  it('sends stateless structured requests and extracts model text, excluding thoughts', async () => {
    const fetcher = vi.fn<typeof fetch>().mockResolvedValue(new Response(JSON.stringify({ status: 'completed', steps: [{ type: 'thought', content: [{ type: 'text', text: 'private' }] }, { type: 'model_output', content: [{ type: 'text', text: JSON.stringify(answer) }] }] })));
    expect(await generateAnswer(input, 'secret', 'gemini-helium', undefined, fetcher)).toEqual(answer);
    const [url, init] = fetcher.mock.calls[0];
    expect(url).toBe('https://generativelanguage.googleapis.com/v1beta/interactions');
    expect(init?.headers).toMatchObject({ 'x-goog-api-key': 'secret', 'Api-Revision': '2026-05-20' });
    expect(JSON.parse(init?.body as string)).toMatchObject({ store: false, model: 'gemini-helium', response_format: { mime_type: 'application/json' } });
  });
  it('maps rate limits and invalid generated output into actionable errors', async () => {
    const limited = vi.fn<typeof fetch>().mockResolvedValue(new Response('{}', { status: 429 }));
    await expect(generateAnswer(input, 'key', 'gemini-helium', undefined, limited)).rejects.toMatchObject({ status: 429 });
    const invalid = vi.fn<typeof fetch>().mockResolvedValue(new Response(JSON.stringify({ output_text: '{"message":"OK","actions":[{"range":"A1"}]}' })));
    await expect(generateAnswer(input, 'key', 'gemini-helium', undefined, invalid)).rejects.toBeInstanceOf(ApiError);
  });

  it('sends the saved Flash-Lite model and whole-sheet greeting through the hosted chat path in JSON mode', async () => {
    const values = Array.from({ length: 11 }, () => ['', '', '', '', '']);
    const selection = { scope: 'sheet', sheetId: '1', sheetName: 'Sheet1', address: 'C4:G14', values, formulas: values };
    const body = { prompt: 'hello', model: 'gemini-3.5-flash-lite', history: [], selection };
    const greeting = { message: 'Hello! How can I help with your sheet?', actions: [] };
    const fetcher = vi.fn<typeof fetch>(async (_url, init) => {
      const outgoing = JSON.parse(init!.body as string);
      expect(outgoing.model).toBe(body.model);
      expect(outgoing.store).toBe(false);
      expect(outgoing.response_format).toEqual({ type: 'text', mime_type: 'application/json' });
      expect(JSON.parse(outgoing.input)).toMatchObject({ workbook_context: selection, user_request: 'hello' });
      return Response.json({ status: 'completed', steps: [{ type: 'model_output', content: [{ type: 'text', text: JSON.stringify(greeting) }] }] });
    });
    const req = new Request('https://excel.test/api/chat', { method: 'POST', headers: { 'content-type': 'application/json', 'x-gemini-key': 'test-key' }, body: JSON.stringify(body) });
    const result = await handlePagesApi(req, {}, (request, key, model, signal) => generateAnswer(request, key, model, signal, fetcher));
    expect(result.status).toBe(200);
    expect(await result.json()).toEqual(greeting);
    expect(fetcher).toHaveBeenCalledTimes(1);
  });

  it.each([
    [400, 'API_KEY_INVALID', 'Invalid credential', 401, 'active key'],
    [400, '', 'API key not valid. Please pass a valid API key.', 401, 'active key'],
    [403, 'API_KEY_HTTP_REFERRER_BLOCKED', 'Permission denied', 403, 'server-side'],
    [403, 'SERVICE_DISABLED', 'API disabled', 403, 'Enable it'],
    [400, '', 'User location is not supported for the API use.', 403, 'region'],
    [400, '', 'Free tier is not available in your country. Please enable billing.', 403, 'billing'],
    [404, '', 'Model not found', 400, 'selected model'],
    [400, '', 'Invalid JSON payload received.', 502, 'request format'],
    [400, '', 'The input token count exceeds the maximum.', 400, 'fewer cells'],
    [400, '', 'Unexpected validation issue', 400, 'HTTP 400'],
  ] as const)('classifies Google %s %s %s without echoing private content', async (status, reason, message, expectedStatus, hint) => {
    const error = { code: status, message: `${message} test-private-data`, details: [{ reason, metadata: { credential: 'test-private-data' } }] };
    // Some Google gateways wrap the usual {error: ...} envelope in an array.
    for (const payload of [{ error }, [{ error }]]) {
      const fetcher = vi.fn<typeof fetch>().mockResolvedValue(Response.json(payload, { status }));
      const failure = await generateAnswer(input, 'test-private-data', 'gemini-3.5-flash-lite', undefined, fetcher).catch((e: unknown) => e);
      expect(failure).toMatchObject({ status: expectedStatus, message: expect.stringContaining(hint) });
      expect(String(failure)).not.toContain('test-private-data');
      expect(fetcher).toHaveBeenCalledTimes(1);
    }
  });
});
