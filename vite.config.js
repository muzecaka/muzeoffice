import { defineConfig } from 'vite';
import { VitePWA } from 'vite-plugin-pwa';

export default defineConfig({
  build: {
    target: 'es2022',
    chunkSizeWarningLimit: 4000,
  },
  worker: { format: 'es' },
  plugins: [
    VitePWA({
      registerType: 'autoUpdate',
      injectRegister: false,
      includeAssets: ['favicon-48.png', 'logo-160.png', 'apple-touch-icon-180x180.png'],
      manifest: {
        name: 'MuzeOffice',
        short_name: 'MuzeOffice',
        description: 'Free offline office suite: documents, spreadsheets, presentations, PDF tools and file conversion. No subscriptions.',
        theme_color: '#011d8f',
        background_color: '#011d8f',
        display: 'standalone',
        start_url: './',
        scope: './',
        icons: [
          { src: 'pwa-64x64.png', sizes: '64x64', type: 'image/png' },
          { src: 'pwa-192x192.png', sizes: '192x192', type: 'image/png' },
          { src: 'pwa-512x512.png', sizes: '512x512', type: 'image/png' },
          { src: 'maskable-icon-512x512.png', sizes: '512x512', type: 'image/png', purpose: 'maskable' },
        ],
        // Lets the installed desktop app open files directly from the OS ("Open with MuzeOffice").
        file_handlers: [
          {
            action: './',
            accept: {
              'application/pdf': ['.pdf'],
              'application/vnd.openxmlformats-officedocument.wordprocessingml.document': ['.docx'],
              'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
              'application/vnd.ms-excel': ['.xls'],
              'text/csv': ['.csv'],
              'application/vnd.oasis.opendocument.spreadsheet': ['.ods'],
              'application/vnd.openxmlformats-officedocument.presentationml.presentation': ['.pptx'],
              'text/plain': ['.txt'],
              'text/markdown': ['.md'],
              'text/html': ['.html', '.htm'],
            },
          },
        ],
        // Android: lets the installed app appear in the system Share menu (handled in public/share-target.js).
        share_target: {
          action: './share-target',
          method: 'POST',
          enctype: 'multipart/form-data',
          params: {
            title: 'title',
            text: 'text',
            url: 'url',
            files: [{
              name: 'files',
              accept: [
                'application/pdf', '.pdf',
                'application/vnd.openxmlformats-officedocument.wordprocessingml.document', '.docx',
                'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', '.xlsx',
                'application/vnd.ms-excel', '.xls',
                'application/vnd.oasis.opendocument.spreadsheet', '.ods',
                'application/vnd.openxmlformats-officedocument.presentationml.presentation', '.pptx',
                'text/csv', '.csv', 'text/plain', '.txt', 'text/markdown', '.md', 'text/html', '.html',
                'image/*',
              ],
            }],
          },
        },
      },
      workbox: {
        importScripts: ['share-target.js'],
        skipWaiting: true,
        clientsClaim: true,
        cleanupOutdatedCaches: true,
        globPatterns: ['**/*.{js,mjs,css,html,svg,png,ico,woff2}', 'pdfjs/**/*'],
        // The background remover (~20 MB) is cached the first time it is used, not at install.
        globIgnores: ['models/**', '**/*.wasm'],
        runtimeCaching: [{
          urlPattern: ({ url }) => url.pathname.startsWith('/models/') || /\/assets\/ort[^/]*\.(wasm|js)$/.test(url.pathname),
          handler: 'CacheFirst',
          options: { cacheName: 'muze-ai', expiration: { maxEntries: 10 } },
        }],
        navigateFallbackDenylist: [/^\/(privacy|terms|share-retry)\.html/, /^\/api\//],
        maximumFileSizeToCacheInBytes: 15 * 1024 * 1024,
      },
    }),
  ],
});
