interface ManifestContext {
  request: Request;
  env: { ASSETS: { fetch(request: Request): Promise<Response> } };
}

export async function onRequest({ request, env }: ManifestContext): Promise<Response> {
  const headers = {
    'Content-Type': 'application/xml; charset=utf-8',
    'Content-Disposition': 'attachment; filename="manifest.xml"',
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff',
  };
  if (request.method !== 'GET' && request.method !== 'HEAD') {
    return new Response(null, { status: 405, headers: { Allow: 'GET, HEAD' } });
  }
  // ASSETS bypasses Functions. A fresh GET avoids HEAD/conditional headers hiding the template body.
  const url = new URL('/manifest.xml', request.url);
  const asset = await env.ASSETS.fetch(new Request(url));
  const template = await asset.text();
  if (!asset.ok || !template.includes('<OfficeApp ') || !template.includes('https://localhost:3000')) {
    return new Response('Manifest unavailable. Rebuild with npm run build:pages.', { status: 500, headers: { 'Cache-Control': 'no-store' } });
  }
  const origin = url.origin.replaceAll('&', '&amp;').replaceAll('"', '&quot;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
  const manifest = template.replaceAll('https://localhost:3000', origin);
  return new Response(request.method === 'HEAD' ? null : manifest, { headers });
}
