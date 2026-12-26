// Dependency-free PNG icons for the Office ribbon. Run with node scripts/make-icons.mjs.
import { deflateSync } from 'node:zlib';
import { mkdirSync, writeFileSync } from 'node:fs';
function crc32(buffer) {
  let crc = 0xffffffff;
  for (const byte of buffer) { crc ^= byte; for (let i = 0; i < 8; i++) crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0); }
  return (crc ^ 0xffffffff) >>> 0;
}
function chunk(type, data) {
  const body = Buffer.concat([Buffer.from(type), data]);
  const size = Buffer.alloc(4); size.writeUInt32BE(data.length);
  const crc = Buffer.alloc(4); crc.writeUInt32BE(crc32(body));
  return Buffer.concat([size, body, crc]);
}
mkdirSync('public/icons', { recursive: true });
for (const size of [16, 32, 80]) {
  const rows = [];
  for (let y = 0; y < size; y++) {
    const row = Buffer.alloc(1 + size * 4);
    for (let x = 0; x < size; x++) {
      const dx = (x + .5) / size - .5, dy = (y + .5) / size - .5;
      const radius = Math.sqrt(dx * dx + dy * dy);
      const mark = radius < .31 && (Math.abs(dx) < .032 || Math.abs(dy) < .032 || Math.abs(dx - dy) < .045 || Math.abs(dx + dy) < .045);
      row.set(mark ? [230, 240, 214, 255] : [35, 93, 70, 255], 1 + x * 4);
    }
    rows.push(row);
  }
  const header = Buffer.alloc(13); header.writeUInt32BE(size, 0); header.writeUInt32BE(size, 4); header[8] = 8; header[9] = 6;
  const png = Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk('IHDR', header), chunk('IDAT', deflateSync(Buffer.concat(rows))), chunk('IEND', Buffer.alloc(0))]);
  writeFileSync(`public/icons/icon-${size}.png`, png);
}
console.log('Created Office ribbon icons (16, 32, 80px).');
