import express from 'express';
import { rateLimit } from 'express-rate-limit';
import { DEFAULT_MODEL, MAX_REQUEST_BYTES, requestSchema } from '../shared/contracts';
import { ApiError, generateAnswer } from './gemini';

export function createApp(options: { apiKey?: string; model?: string; generate?: typeof generateAnswer } = {}) {
  const app = express();
  app.disable('x-powered-by');
  app.use('/api', (_req, res, next) => { res.setHeader('Cache-Control', 'no-store'); next(); });
  app.get('/api/config', (_req, res) => res.json({ configured: Boolean(options.apiKey), model: options.model || DEFAULT_MODEL }));
  app.use('/api/chat', rateLimit({ windowMs: 60000, limit: 20, standardHeaders: 'draft-8', legacyHeaders: false, message: { error: 'Too many requests. Please wait a minute.' } }));
  app.post('/api/chat', (req, res, next) => {
    const origin = req.get('origin');
    if (origin) {
      try {
        if (new URL(origin).host !== req.get('host')) return res.status(403).json({ error: 'Requests must come from this add-in.' });
      } catch { return res.status(403).json({ error: 'Invalid origin.' }); }
    }
    if (!req.is('application/json')) return res.status(415).json({ error: 'JSON request required.' });
    next();
  }, express.json({ limit: MAX_REQUEST_BYTES }), async (req, res) => {
    const parsed = requestSchema.safeParse(req.body);
    if (!parsed.success) return res.status(400).json({ error: 'Check your prompt and context: Whole sheet supports 20,000 cells; Selection supports 2,000.' });
    const apiKey = req.get('x-gemini-key')?.trim() || options.apiKey;
    if (!apiKey) return res.status(401).json({ error: 'Add your Gemini API key in Settings to get started.' });
    if (apiKey.length > 256 || /[\r\n]/.test(apiKey)) return res.status(400).json({ error: 'Invalid API key.' });
    const controller = new AbortController();
    res.on('close', () => { if (!res.writableEnded) controller.abort(); });
    try {
      const answer = await (options.generate ?? generateAnswer)(parsed.data, apiKey, parsed.data.model || options.model || DEFAULT_MODEL, controller.signal);
      res.json(answer);
    } catch (error) {
      const status = error instanceof ApiError ? error.status : 500;
      res.status(status).json({ error: error instanceof ApiError ? error.message : 'Something went wrong. Please try again.' });
    }
  });
  app.use('/api', (_req, res) => res.status(404).json({ error: 'Unknown API endpoint.' }));
  app.use((error: { type?: string; status?: number }, _req: express.Request, res: express.Response, next: express.NextFunction) => {
    if (error.type === 'entity.too.large') return res.status(413).json({ error: 'The sheet data and chat exceed 2 MB. Choose Selection to share fewer cells, or start a new conversation.' });
    if (error.status === 400) return res.status(400).json({ error: 'Invalid JSON request.' });
    next(error);
  });
  return app;
}
