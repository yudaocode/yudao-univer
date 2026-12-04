import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const pkgRoot = path.resolve(__dirname, '..');
const manifest = JSON.parse(fs.readFileSync(path.join(pkgRoot, 'manifest.json'), 'utf8'));

const SOURCES = {
  normal: 'https://fonts.gstatic.com/s/notosanssc/v41/k3kCo84MPvpLmixcA63oeAL7Iqp5IZJF9bmaG9_FnYw.ttf',
  bold: 'https://fonts.gstatic.com/s/notosanssc/v41/k3kCo84MPvpLmixcA63oeAL7Iqp5IZJF9bmaGzjCnYw.ttf',
};

fs.mkdirSync(path.join(pkgRoot, 'fonts'), { recursive: true });

for (const [weight, entry] of Object.entries(manifest.fonts)) {
  const dest = path.join(pkgRoot, entry.file);
  if (!fs.existsSync(dest)) {
    const resp = await fetch(SOURCES[weight]);
    if (!resp.ok) {
      throw new Error(`HTTP ${resp.status} fetching ${SOURCES[weight]}`);
    }
    fs.writeFileSync(dest, new Uint8Array(await resp.arrayBuffer()));
  }
  const buf = fs.readFileSync(dest);
  const actualSri = `sha384-${crypto.createHash('sha384').update(buf).digest('base64')}`;
  if (buf.length !== entry.size || actualSri !== entry.integrity) {
    throw new Error(
      `Font verification failed for ${entry.file}: size=${buf.length} (expected ${entry.size}), integrity=${actualSri}`
    );
  }
  console.log(`[pdf-fonts] Verified ${entry.file} (${buf.length} bytes, ${actualSri})`);
}
