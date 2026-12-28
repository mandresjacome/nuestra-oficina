import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';

/**
 * Hosting contract sentinel (Cloudflare Pages). Three of the campaign's
 * production-only defects lived in this layer (a vendor loader stuck behind
 * the index.html -> directory 308, the font catalog shipped without a cache
 * rule, sw.js/HTML that must never be cached). Pin the rules the app relies
 * on so an edit to public/_headers / _redirects / sw.js that drops one turns
 * red here first. The rules themselves are exercised for real by the
 * `e2e-pages` job (wrangler pages dev) and the production smoke.
 */
const ROOT = resolve(__dirname, '../..');
/** The x2t module, shipped brotli-compressed under its plain name. */
const WASM_PATH = '/sdkjs/common/wasm/x2t/x2t.wasm.br';
const read = (rel: string) => readFileSync(resolve(ROOT, rel), 'utf8');

/** Parse the simple `_headers` format into { path: { header: value } }. */
function parseHeaders(src: string): Record<string, Record<string, string>> {
  const out: Record<string, Record<string, string>> = {};
  let current: string | null = null;
  for (const raw of src.split('\n')) {
    const line = raw.replace(/#.*$/, '').trimEnd();
    if (!line.trim()) continue;
    if (!/^\s/.test(line)) {
      current = line.trim();
      out[current] = {};
    } else if (current) {
      const idx = line.indexOf(':');
      out[current][line.slice(0, idx).trim().toLowerCase()] = line.slice(idx + 1).trim();
    }
  }
  return out;
}

describe('public/_headers', () => {
  const rules = parseHeaders(read('public/_headers'));
  const cc = (path: string) => rules[path]?.['cache-control'];

  it('restricts executable code only on the WebLLM Worker response', () => {
    expect(rules['/assets/webllm.worker-*.js']?.['content-security-policy']).toBe(
      "default-src 'none'; script-src 'self' 'wasm-unsafe-eval'; connect-src 'self' https: http: blob:; worker-src 'self' blob:",
    );
    for (const path of ['/*', '/assets/*', '/web-apps/*', '/sdkjs/*'])
      expect(rules[path]?.['content-security-policy']).toBeUndefined();
  });

  it('enables local WASM multithreading on every static response', () => {
    expect(rules['/*']?.['cross-origin-opener-policy']).toBe('same-origin');
    expect(rules['/*']?.['cross-origin-embedder-policy']).toBe('require-corp');
  });

  it('keeps deploy-coupled files uncacheable (a stale one breaks the shell)', () => {
    const deployCoupled = [
      '/sw.js',
      '/sw-register.js',
      '/landing.css',
      '/landing-prefetch.js',
      '/ranui/*',
      // Its message protocol changes with the app bundle that posts to it.
      '/libs/sheetjs/convert.worker.js',
    ];
    for (const p of deployCoupled) {
      expect(cc(p), p).toBe('no-cache');
    }
  });

  it('never caches the deployment identity on Pages or the local production preview', () => {
    expect(cc('/build-identity.json')).toBe('no-store');
    expect(read('vite.config.ts')).toContain("'/build-identity.json'");
    expect(read('vite.config.ts')).toContain("res.setHeader('Cache-Control', 'no-store')");
  });

  it('declares the x2t wasm pre-encoded, which is the only thing that makes it loadable', () => {
    // The file under that name holds brotli bytes (6.6 MB, against 42.1 MB
    // raw and 9.0 MB for the best gzip). The browser decoding it at the
    // network layer is what lets `instantiateStreaming` compile the module
    // straight off the response with nothing in our code decompressing
    // anything. Drop this line and every host serves an opaque blob: x2t
    // never instantiates and no document opens at all.
    expect(rules[WASM_PATH]?.['content-encoding']).toBe('br');
  });

  it('keeps hashed/immutable assets long-lived: build assets, font catalog, vendor engine binaries', () => {
    for (const p of [
      '/assets/*',
      '/fonts/*',
      WASM_PATH,
      '/sdkjs/pdf/src/engine/drawingfile.wasm',
      '/sdkjs/pdf/src/engine/cmap.bin',
      '/sdkjs/common/libfont/engine/fonts.wasm',
      '/ran-tokens.*.css',
    ]) {
      expect(cc(p), p).toMatch(/max-age=31536000.*immutable/);
    }
    expect(rules['/sdkjs/pdf/src/engine/cmap.bin']?.['content-type']).toBe('font/ttf');
  });

  it('does not make patched vendor trees immutable (x2t_helper.js and editor HTML must revalidate)', () => {
    for (const p of Object.keys(rules)) {
      if (/^\/(sdkjs|web-apps)\/\*$/.test(p) || p === '/sdkjs/*' || p === '/web-apps/*') {
        expect(cc(p) ?? '').not.toMatch(/immutable/);
      }
    }
    expect(Object.keys(rules).some((p) => p.startsWith('/sdkjs/common/wasm/x2t/x2t_helper'))).toBe(false);
  });

  /**
   * The catalog files have no extension, so Pages typed them
   * application/octet-stream -- not on Cloudflare's compressible list, so
   * production shipped every font byte uncompressed (a 16 MB CJK face that
   * gzips to 9.9 MB). Declaring font/ttf is what puts them back on it. The
   * bytes are an XOR-prefixed TTF read through XHR arraybuffer, so the label
   * never has to be parseable as a webfont.
   */
  it('declares a compressible Content-Type on the font catalog', () => {
    expect(rules['/fonts/*']?.['content-type']).toBe('font/ttf');
  });

  it('keeps vendor trees and the font catalog out of search indexes, and our pages in', () => {
    const robots = (path: string) => rules[path]?.['x-robots-tag'];
    for (const p of ['/web-apps/*', '/sdkjs/*', '/fonts/*']) expect(robots(p), p).toMatch(/noindex/);
    for (const p of ['/*', '/documentos/*', '/assets/*']) expect(robots(p), p).toBeUndefined();
  });
});

describe('index.html -> directory normalization awareness', () => {
  it('the app never relies on the vendor common loader for PDFs (it breaks behind the 308)', () => {
    const src = read('lib/onlyoffice-editor.ts');
    expect(src).toMatch(/isForm:\s*false/);
  });
});
