import { defineConfig } from 'vite';

// Web build (`npm run build:web`): static files for a subfolder of a website, output in dist-web/.
// Strict CSP with no network access: the app never needs to talk to a server.
const WEB_CSP =
  "default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; font-src 'self' data:; connect-src 'none'; object-src 'none'; base-uri 'self'; form-action 'none'";

export default defineConfig(({ mode }) => {
  const web = mode === 'web';
  return {
    clearScreen: false,
    base: web ? './' : '/',
    server: { port: 1420, strictPort: true },
    build: { target: 'es2022', sourcemap: false, chunkSizeWarningLimit: 2000, ...(web ? { outDir: 'dist-web', emptyOutDir: true } : {}) },
    plugins: web
      ? [
          {
            name: 'sheetly-web-html',
            transformIndexHtml: (html: string) =>
              html.replace(
                '<title>',
                `<meta http-equiv="Content-Security-Policy" content="${WEB_CSP}" />\n    <meta name="description" content="Sheetly: a free spreadsheet that runs in your browser. Your files never leave your computer." />\n    <link rel="icon" type="image/svg+xml" href="./icon.svg" />\n    <title>`,
              ),
          },
        ]
      : [],
    test: { include: ['tests/**/*.test.ts'] },
  } as any;
});
