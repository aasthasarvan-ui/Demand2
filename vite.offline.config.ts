// Ensure React & Vite OXC JSX transform emit production react/jsx-runtime (jsx/jsxs),
// NEVER jsxDEV (react-jsx-dev-runtime.production.js sets exports.jsxDEV = undefined).
process.env.NODE_ENV = 'production';

import tailwindcss from '@tailwindcss/vite';
import react from '@vitejs/plugin-react';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { defineConfig, Plugin } from 'vite';

const ROOT_DIR = path.dirname(fileURLToPath(import.meta.url));
const OFFLINE_OUTPUT_FILE = path.resolve(ROOT_DIR, 'public/gaadidispatch-offline.html');
const OFFLINE_TMP_OUT_DIR = path.resolve(ROOT_DIR, '.offline-build-tmp');

function offlinePwaVirtualMock(): Plugin {
  const virtualId = '\0offline-pwa-register-mock';
  return {
    name: 'offline-pwa-virtual-mock',
    enforce: 'pre',
    resolveId(id) {
      if (id === 'virtual:pwa-register/react' || id === '/@vite-plugin-pwa/pwa-entry-point-loaded') {
        return virtualId;
      }
      return null;
    },
    load(id) {
      if (id === virtualId) {
        return `export function useRegisterSW() {
  return {
    needRefresh: [false, () => {}],
    offlineReady: [false, () => {}],
    updateServiceWorker: async () => {},
  };
}
export default function registerDevSW() {}
`;
      }
      return null;
    },
  };
}

function readPublicAssetDataUri(relPath: string, mimeType: string): string | null {
  try {
    const absPath = path.resolve(ROOT_DIR, 'public', relPath);
    if (!fs.existsSync(absPath)) return null;
    const buf = fs.readFileSync(absPath);
    return `data:${mimeType};base64,${buf.toString('base64')}`;
  } catch {
    return null;
  }
}

function sanitizeInlineJsForHtmlScriptTag(js: string): string {
  return js
    .replace(/<\/script/gi, '\\x3c/script')
    .replace(/<script/gi, '\\x3cscript')
    .replace(/<!--/g, '\\x3c!--');
}

function singleFileOfflineHtmlPlugin(): Plugin {
  return {
    name: 'gaadidispatch-singlefile-offline-html',
    apply: 'build',
    enforce: 'post',
    generateBundle(_options, bundle) {
      const htmlEntry = Object.entries(bundle).find(
        ([fileName, item]) => item.type === 'asset' && fileName === 'index.html'
      );
      if (!htmlEntry || htmlEntry[1].type !== 'asset') {
        throw new Error('Could not find index.html asset in offline bundle.');
      }

      let html =
        typeof htmlEntry[1].source === 'string'
          ? htmlEntry[1].source
          : new TextDecoder().decode(htmlEntry[1].source);

      const cssChunks: string[] = [];
      const jsChunks: string[] = [];

      for (const [fileName, item] of Object.entries(bundle)) {
        if (item.type === 'asset' && fileName.endsWith('.css')) {
          const cssText =
            typeof item.source === 'string'
              ? item.source
              : new TextDecoder().decode(item.source);
          cssChunks.push(cssText);
          delete bundle[fileName];
        } else if (item.type === 'chunk' && fileName.endsWith('.js')) {
          jsChunks.push(item.code);
          delete bundle[fileName];
        }
      }

      if (jsChunks.length === 0) {
        throw new Error('No JavaScript bundle chunk generated for offline HTML build.');
      }

      const combinedCss = cssChunks.join('\n').replace(/<\/style/gi, '\\3c /style');
      const combinedJs = sanitizeInlineJsForHtmlScriptTag(jsChunks.join('\n'));

      html = html.replace(/<script\b[^>]*src="[^"]*"[^>]*><\/script>\s*/gi, '');
      html = html.replace(/<link\b[^>]*rel=["']stylesheet["'][^>]*href=["'][^"']*\.css[^"']*["'][^>]*>\s*/gi, '');
      html = html.replace(/<link\b[^>]*rel=["']modulepreload["'][^>]*>\s*/gi, '');

      const iconSvgDataUri = readPublicAssetDataUri('icon.svg', 'image/svg+xml');
      if (iconSvgDataUri) {
        html = html.replace(
          /<link\s+rel=["']icon["'][^>]*href=["'](?:\.?\/)?icon\.svg["'][^>]*\/?>/i,
          () => `<link rel="icon" type="image/svg+xml" href="${iconSvgDataUri}" />`
        );
      } else {
        html = html.replace(/<link\s+rel=["']icon["'][^>]*href=["'](?:\.?\/)?icon\.svg["'][^>]*\/?>\s*/i, '');
      }

      const appleIconDataUri = readPublicAssetDataUri('apple-touch-icon.png', 'image/png');
      if (appleIconDataUri) {
        html = html.replace(
          /<link\s+rel=["']apple-touch-icon["'][^>]*href=["'](?:\.?\/)?apple-touch-icon\.png["'][^>]*\/?>/i,
          () => `<link rel="apple-touch-icon" sizes="180x180" href="${appleIconDataUri}" />`
        );
      } else {
        html = html.replace(/<link\s+rel=["']apple-touch-icon["'][^>]*\/?>\s*/i, '');
      }

      const headInject = [
        '    <meta name="gd-standalone-offline" content="1" />',
        '    <script id="gd-offline-boot">window.__GD_STANDALONE_OFFLINE__ = true;</script>',
        combinedCss ? `    <style data-gd-bundle="1">\n${combinedCss}\n    </style>` : '',
      ]
        .filter(Boolean)
        .join('\n');

      html = html.replace('</head>', () => `${headInject}\n  </head>`);
      html = html.replace(
        '</body>',
        () => `    <script data-gd-bundle="1">\n${combinedJs}\n    </script>\n  </body>`
      );

      fs.mkdirSync(path.dirname(OFFLINE_OUTPUT_FILE), { recursive: true });
      fs.writeFileSync(OFFLINE_OUTPUT_FILE, html, 'utf8');
      delete bundle[htmlEntry[0]];
    },
    closeBundle() {
      try {
        if (fs.existsSync(OFFLINE_TMP_OUT_DIR)) {
          fs.rmSync(OFFLINE_TMP_OUT_DIR, { recursive: true, force: true });
        }
      } catch {
        // Ignore temp dir cleanup issues
      }
    },
  };
}

export default defineConfig({
  base: './',
  mode: 'production',
  plugins: [
    offlinePwaVirtualMock(),
    react(),
    tailwindcss(),
    singleFileOfflineHtmlPlugin(),
  ],
  define: {
    'import.meta.env.DEV': 'false',
    'import.meta.env.PROD': 'true',
    'import.meta.env.MODE': '"production"',
    'process.env.NODE_ENV': '"production"',
  },
  resolve: {
    alias: {
      '@': path.resolve(ROOT_DIR, '.'),
    },
  },
  build: {
    outDir: OFFLINE_TMP_OUT_DIR,
    emptyOutDir: true,
    copyPublicDir: false,
    cssCodeSplit: false,
    assetsInlineLimit: 100_000_000,
    sourcemap: false,
    rollupOptions: {
      output: {
        format: 'iife',
        name: 'GaadiDispatchStandaloneApp',
        inlineDynamicImports: true,
      },
    },
  },
});
