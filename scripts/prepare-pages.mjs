import { copyFile } from 'node:fs/promises';

await copyFile(new URL('../manifest.xml', import.meta.url), new URL('../dist/manifest.xml', import.meta.url));
console.log('Pages assets ready. /manifest.xml will use the deployed origin automatically.');
