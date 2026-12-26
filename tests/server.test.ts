import { describe, expect, it, vi } from 'vitest';
import request from 'supertest';
import { createApp } from '../server/app';
import { ApiError, generateAnswer } from '../server/gemini';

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
});
