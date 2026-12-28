import fs from 'node:fs';
import path, { resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { defineConfig, type Plugin } from 'vite';
import { workspaceSourceAliases } from './bin/workspace-aliases.mjs';

const __filename = fileURLToPath(import.meta.url);

const __dirname = path.dirname(__filename);

// Resolve clean URLs to their .html files (/editor, /hojas/editor) so dev and
// `vite preview` behave like Cloudflare Pages in production, where
// extensionless URLs auto-resolve and /dir 308-redirects to /dir/.
const cleanUrls = (publicDirName: string): Plugin => {
  const middlewareFor = (root: string) => {
    return (
      req: import('node:http').IncomingMessage,
      res: import('node:http').ServerResponse,
      next: () => void,
    ): void => {
      const [pathname, query] = (req.url ?? '/').split('?');
      if (pathname === '/' || pathname.includes('.')) return next();
      // Vite HTML entries at the project root (/editor -> editor.html) resolve
      // like the static pages under public/ do; Cloudflare Pages does the same.
      if (fs.existsSync(path.join(__dirname, `${pathname}.html`))) {
        req.url = `${pathname}.html${query ? `?${query}` : ''}`;
        return next();
      }
      if (!pathname.endsWith('/') && fs.existsSync(path.join(root, pathname, 'index.html'))) {
        // directory URL without slash: redirect like Cloudflare Pages does
        res.writeHead(308, { Location: `${pathname}/${query ? `?${query}` : ''}` });
        res.end();
        return;
      }
      const candidate = pathname.endsWith('/') ? `${pathname}index.html` : `${pathname}.html`;
      if (fs.existsSync(path.join(root, candidate))) req.url = candidate + (query ? `?${query}` : '');
      next();
    };
  };
  return {
    name: 'clean-urls',
    configureServer(server) {
      server.middlewares.use(middlewareFor(path.join(__dirname, publicDirName)));
    },
    configurePreviewServer(server) {
      server.middlewares.use(middlewareFor(path.join(__dirname, path.basename(server.config.build.outDir))));
    },
  };
};

// Vite's static handler returns 304 before applying configured headers.
// Set isolation policy before that handler so revalidated Worker responses
// retain the same policy as their initial 200 response (required by WebKit).
const localIsolationHeaders = (): Plugin => {
  const middleware = (
    req: import('node:http').IncomingMessage,
    res: import('node:http').ServerResponse,
    next: () => void,
  ): void => {
    if ((req.url ?? '').split('?')[0] === '/build-identity.json') res.setHeader('Cache-Control', 'no-store');
    res.setHeader('Cross-Origin-Opener-Policy', 'same-origin');
    res.setHeader('Cross-Origin-Embedder-Policy', 'require-corp');
    next();
  };
  return {
    name: 'local-isolation-headers',
    configureServer(server) {
      server.middlewares.use(middleware);
    },
    configurePreviewServer(server) {
      server.middlewares.use(middleware);
    },
  };
};

// The x2t WASM is stored as brotli bytes under its plain `.wasm` name, so the
// browser decodes it at the network layer and `instantiateStreaming` can
// compile it straight off the response (see public/_headers for why). Vite
// serves public/ and dist/ as plain files and would hand over the compressed
// bytes unlabelled, so dev and preview need the same declaration Cloudflare
// Pages and static-web-server get from their own config.
const BROTLI_ASSETS = ['/sdkjs/common/wasm/x2t/x2t.wasm.br'];

const precompressedAssets = (): Plugin => {
  const middleware = (
    req: import('node:http').IncomingMessage,
    res: import('node:http').ServerResponse,
    next: () => void,
  ): void => {
    const pathname = (req.url ?? '/').split('?')[0];
    if (BROTLI_ASSETS.includes(pathname)) {
      // Content-Encoding only: the loader labels the response
      // application/wasm itself, and a compressible Content-Type is exactly
      // what makes wrangler re-compress the file (see public/_headers).
      res.setHeader('Content-Encoding', 'br');
    }
    next();
  };
  return {
    name: 'precompressed-assets',
    configureServer(server) {
      server.middlewares.use(middleware);
    },
    configurePreviewServer(server) {
      server.middlewares.use(middleware);
    },
  };
};

// The model Worker needs its own response policy; document meta CSP does not
// restrict this module Worker. Keep legacy vendor scripts outside this scope.
const MODEL_WORKER_CSP =
  "default-src 'none'; script-src 'self' 'wasm-unsafe-eval'; connect-src 'self' https: http: blob:; worker-src 'self' blob:";
const modelWorkerCsp = (): Plugin => {
  const middleware = (
    req: import('node:http').IncomingMessage,
    res: import('node:http').ServerResponse,
    next: () => void,
  ): void => {
    const pathname = (req.url ?? '/').split('?')[0];
    if (
      /^\/assets\/webllm\.worker-[A-Za-z0-9_-]+\.js$/.test(pathname) ||
      pathname.endsWith('/packages/agent-core/dist/llm/webllm.worker.js') ||
      pathname.endsWith('/packages/agent-core/src/llm/webllm.worker.ts')
    ) {
      res.setHeader('Content-Security-Policy', MODEL_WORKER_CSP);
    }
    next();
  };
  return {
    name: 'model-worker-csp',
    configureServer(server) {
      server.middlewares.use(middleware);
    },
    configurePreviewServer(server) {
      server.middlewares.use(middleware);
    },
  };
};

// The same legal notices must be available in dev and on the published site.
const legalNotices = (): Plugin => {
  const copy = () => {
    for (const name of ['LICENSE', 'NOTICE']) {
      fs.copyFileSync(path.join(__dirname, name), path.join(__dirname, 'public', name));
    }
  };
  return { name: 'legal-notices', buildStart: copy, configureServer: copy };
};

export default defineConfig(({ command }) => {
  const publicDirName = 'public';

  return {
    base: './',
    publicDir: publicDirName,
    server: {
      headers: { 'Cross-Origin-Opener-Policy': 'same-origin', 'Cross-Origin-Embedder-Policy': 'require-corp' },
    },
    preview: {
      headers: { 'Cross-Origin-Opener-Policy': 'same-origin', 'Cross-Origin-Embedder-Policy': 'require-corp' },
    },
    // A policy change must invalidate immutable Worker URLs, including old SW caches.
    worker: {
      plugins: () => [
        {
          name: 'model-worker-policy-version',
          renderChunk(code) {
            // Observable Worker-only metadata ensures minification retains the policy
            // fingerprint, so a response-policy change gets a new immutable URL.
            return {
              code:
                code +
                '\nObject.defineProperty(self,"__localModelWorkerCsp",{value:' +
                JSON.stringify(MODEL_WORKER_CSP) +
                '});',
              map: null,
            };
          },
        },
      ],
    },
    build: {
      outDir: 'dist',
      manifest: true,
      // The editor, and the template office-home/build.mjs turns into the front
      // page and the start page of each program.
      rollupOptions: {
        input: {
          editor: resolve(__dirname, 'editor.html'),
          home: resolve(__dirname, 'office-home/home.html'),
        },
      },
    },
    plugins: [
      localIsolationHeaders(),
      modelWorkerCsp(),
      legalNotices(),
      precompressedAssets(),
      cleanUrls(publicDirName),
    ],
    resolve: {
      // One wildcard, matching tsconfig's `"@/*": ["./*"]`, so `@/lib/x`
      // resolves the same way for tsc and for the bundler. The five
      // directory-specific aliases that used to live here pointed at
      // `store/` and `assets/`, which do not exist in this repo.
      alias: [{ find: '@', replacement: __dirname }, ...(command === 'serve' ? workspaceSourceAliases(__dirname) : [])],
      extensions: ['.mjs', '.js', '.ts', '.jsx', '.tsx', '.json'],
    },
  };
});
