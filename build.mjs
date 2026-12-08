/**
 * Build script for DeepResearchtoWord Chrome Extension (MV3)
 * Bundles content script, background worker, and popup script into ./dist/
 */

import esbuild from 'esbuild';
import fs from 'node:fs';
import path from 'node:path';
import zlib from 'node:zlib';

const ROOT = process.cwd();
const SRC = path.join(ROOT, 'src');
const DIST = path.join(ROOT, 'dist');

function ensureDir(dir) {
  fs.mkdirSync(dir, { recursive: true });
}

function copyFile(from, to) {
  ensureDir(path.dirname(to));
  fs.copyFileSync(from, to);
}

function copyDir(from, to) {
  ensureDir(to);
  for (const entry of fs.readdirSync(from, { withFileTypes: true })) {
    const srcPath = path.join(from, entry.name);
    const dstPath = path.join(to, entry.name);
    if (entry.isDirectory()) {
      copyDir(srcPath, dstPath);
    } else {
      fs.copyFileSync(srcPath, dstPath);
    }
  }
}

/**
 * Pure-Node RGBA PNG encoder to generate crisp rounded-square Word+Gemini icons (16, 32, 48, 128).
 */
function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) {
      c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function makePngChunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const typeBuf = Buffer.from(type, 'ascii');
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
  return Buffer.concat([len, typeBuf, data, crcBuf]);
}

function encodePng(width, height, rgba) {
  const signature = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const stride = width * 4;
  const raw = Buffer.alloc((stride + 1) * height);
  for (let y = 0; y < height; y++) {
    raw[y * (stride + 1)] = 0; // filter None
    rgba.copy(raw, y * (stride + 1) + 1, y * stride, (y + 1) * stride);
  }
  const compressed = zlib.deflateSync(raw, { level: 9 });

  return Buffer.concat([
    signature,
    makePngChunk('IHDR', ihdr),
    makePngChunk('IDAT', compressed),
    makePngChunk('IEND', Buffer.alloc(0)),
  ]);
}

function renderIconPng(size) {
  const rgba = Buffer.alloc(size * size * 4);
  const r = size * 0.22;

  const setPixel = (x, y, red, green, blue, alpha) => {
    const idx = (y * size + x) * 4;
    rgba[idx] = red;
    rgba[idx + 1] = green;
    rgba[idx + 2] = blue;
    rgba[idx + 3] = alpha;
  };

  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      // Normalized coords 0..1
      const u = (x + 0.5) / size;
      const v = (y + 0.5) / size;

      // Rounded rect signed distance
      const dx = Math.max(0, Math.abs(x + 0.5 - size / 2) - (size / 2 - r));
      const dy = Math.max(0, Math.abs(y + 0.5 - size / 2) - (size / 2 - r));
      const dist = Math.hypot(dx, dy) - r;

      if (dist > 0.5) {
        setPixel(x, y, 0, 0, 0, 0);
        continue;
      }

      const bgAlpha = dist < -0.5 ? 255 : Math.round(Math.max(0, Math.min(1, 0.5 - dist)) * 255);

      // Gradient background: Gemini Blue (#1A73E8) -> Deep Royal Blue (#0B57D0)
      const bgR = Math.round(26 * (1 - v) + 11 * v);
      const bgG = Math.round(115 * (1 - v) + 87 * v);
      const bgB = Math.round(232 * (1 - v) + 208 * v);

      // White document silhouette in center with folded corner
      const inDoc = u >= 0.24 && u <= 0.76 && v >= 0.16 && v <= 0.84;
      const inFoldCut = u + (1 - v) > 1.38; // top-right diagonal fold
      const inFoldTri = inDoc && u >= 0.58 && v <= 0.34 && !inFoldCut;

      let red = bgR;
      let green = bgG;
      let blue = bgB;

      if (inDoc && !inFoldCut) {
        if (inFoldTri) {
          red = 205;
          green = 226;
          blue = 252;
        } else {
          red = 255;
          green = 255;
          blue = 255;
        }

        // Draw crisp "W" letter inside document body using exact line-segment distance
        const wx = (u - 0.30) / 0.40;
        const wy = (v - 0.43) / 0.30;
        if (wx >= -0.05 && wx <= 1.05 && wy >= -0.05 && wy <= 1.05) {
          const distSeg = (px, py, ax, ay, bx, by) => {
            const abx = bx - ax;
            const aby = by - ay;
            const t = Math.max(0, Math.min(1, ((px - ax) * abx + (py - ay) * aby) / (abx * abx + aby * aby)));
            return Math.hypot(px - (ax + t * abx), py - (ay + t * aby));
          };
          const dMin = Math.min(
            distSeg(wx, wy, 0.08, 0.05, 0.28, 0.95),
            distSeg(wx, wy, 0.28, 0.95, 0.50, 0.30),
            distSeg(wx, wy, 0.50, 0.30, 0.72, 0.95),
            distSeg(wx, wy, 0.72, 0.95, 0.92, 0.05)
          );
          if (dMin < 0.075) {
            red = 26;
            green = 115;
            blue = 232;
          }
        }
      }

      setPixel(x, y, red, green, blue, bgAlpha);
    }
  }

  return encodePng(size, size, rgba);
}

async function build() {
  if (fs.existsSync(DIST)) {
    fs.rmSync(DIST, { recursive: true, force: true });
  }
  ensureDir(DIST);

  // 1. Bundle scripts with esbuild (MV3 compatible IIFE bundles, zero remote code)
  await Promise.all([
    esbuild.build({
      entryPoints: [path.join(SRC, 'content/contentMain.js')],
      outfile: path.join(DIST, 'content/content.js'),
      bundle: true,
      format: 'iife',
      target: ['chrome114'],
      minify: true,
      sourcemap: false,
    }),
    esbuild.build({
      entryPoints: [path.join(SRC, 'background/background.js')],
      outfile: path.join(DIST, 'background.js'),
      bundle: true,
      format: 'iife',
      target: ['chrome114'],
      minify: true,
    }),
    esbuild.build({
      entryPoints: [path.join(SRC, 'popup/popup.js')],
      outfile: path.join(DIST, 'popup/popup.js'),
      bundle: true,
      format: 'iife',
      target: ['chrome114'],
      minify: true,
    }),
  ]);

  // 2. Copy static extension files
  copyFile(path.join(SRC, 'manifest.json'), path.join(DIST, 'manifest.json'));
  copyFile(path.join(SRC, 'content/gemini.css'), path.join(DIST, 'content/gemini.css'));
  copyFile(path.join(SRC, 'popup/popup.html'), path.join(DIST, 'popup/popup.html'));
  copyFile(path.join(SRC, 'popup/popup.css'), path.join(DIST, 'popup/popup.css'));
  copyDir(path.join(SRC, '_locales'), path.join(DIST, '_locales'));

  // 3. Generate crisp PNG icons
  const iconsDir = path.join(DIST, 'icons');
  ensureDir(iconsDir);
  for (const size of [16, 32, 48, 128]) {
    fs.writeFileSync(path.join(iconsDir, `icon${size}.png`), renderIconPng(size));
  }

  console.log('Build complete -> dist/');
}

build().catch((err) => {
  console.error('Build failed:', err);
  process.exit(1);
});
