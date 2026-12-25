import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import { VitePWA } from 'vite-plugin-pwa'

const base = '/HSG-Game-Manager/'

export default defineConfig({
  base,

  plugins: [
    react(),

    VitePWA({
      // An installed version must remain usable while an update is downloading.
      // The new worker activates only after all old app windows have closed.
      registerType: 'prompt',
      injectRegister: false,

      includeAssets: [
        'favicon.svg',
      ],

      manifest: {
        name: 'HSG Game Manager',
        short_name: 'HSG Manager',

        description:
          'Hunting Serious Game management and wildlife monitoring',

        start_url: base,
        scope: base,

        display: 'standalone',

        background_color: '#ffffff',
        theme_color: '#176447',

        icons: [
          {
            src: 'icon-192.png',
            sizes: '192x192',
            type: 'image/png',
          },
          {
            src: 'icon-512.png',
            sizes: '512x512',
            type: 'image/png',
          },
        ],
      },

      workbox: {
        // Keep the app shell available for offline launches and navigation.
        navigateFallback: base + 'index.html',
        // Never force a newly downloaded worker onto an in-progress game.
        skipWaiting: false,
        clientsClaim: true,
        // Workbox removes obsolete precache entries only after activation.
        cleanupOutdatedCaches: true,
        globPatterns: [
          '**/*.{js,css,html,svg,png,ico,json,webmanifest,woff,woff2,ttf,otf,jpg,jpeg,webp,avif,gif}',
        ],

        maximumFileSizeToCacheInBytes:
          10 * 1024 * 1024,
      },
    }),
  ],
})