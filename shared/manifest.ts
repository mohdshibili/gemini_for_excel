export function renderManifest(template: string, origin: string) {
  const safeOrigin = origin.replaceAll('&', '&amp;').replaceAll('"', '&quot;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
  return template.replaceAll('https://localhost:3000', safeOrigin);
}
