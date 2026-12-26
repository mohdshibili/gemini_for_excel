import 'dotenv/config';
import express from 'express';
import http from 'node:http';
import https from 'node:https';
import path from 'node:path';
import { readFile } from 'node:fs/promises';
import { createServer as createViteServer } from 'vite';
import { getHttpsServerOptions } from 'office-addin-dev-certs';
import { createApp } from './app';
import { renderManifest } from '../shared/manifest';

const production = process.argv.includes('--production');
const secure = process.env.HTTPS === 'true';
const port = Number(process.env.PORT || 3000);
const host = process.env.HOST || '127.0.0.1';
const app = createApp({ apiKey: process.env.GEMINI_API_KEY, model: process.env.GEMINI_MODEL });
const server = secure ? https.createServer(await getHttpsServerOptions(), app) : http.createServer(app);

const manifestTemplate = await readFile(new URL('../manifest.xml', import.meta.url), 'utf8');
app.get('/manifest.xml', (req, res) => {
  // Excel loads the task pane over HTTPS, including when previewing the site on HTTP localhost.
  const origin = new URL(`https://${req.host}`).origin;
  res.set('Cache-Control', 'no-store').attachment('manifest.xml').type('application/xml').send(renderManifest(manifestTemplate, origin));
});

if (production) {
  app.use(express.static(path.resolve('dist')));
  app.get('/{*path}', (_req, res) => res.sendFile(path.resolve('dist/index.html')));
} else {
  const vite = await createViteServer({ server: { middlewareMode: true, hmr: { server } }, appType: 'spa' });
  app.use(vite.middlewares);
}
server.listen(port, host, () => console.log(`Gemini for Excel: ${secure ? 'https' : 'http'}://localhost:${port}${production ? '' : ' (development)'}`));
server.on('error', (error) => { console.error(error.message); process.exitCode = 1; });
