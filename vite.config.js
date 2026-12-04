import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import { rmSync } from 'node:fs'
import { resolve } from 'node:path'

const offlineApp = {
  name: 'offline-app',
  generateBundle(_, bundle) {
    const assets = Object.keys(bundle)
      .filter((fileName) => fileName !== 'sw.js')
      .map((fileName) => `./${fileName}`)
    const appShell = [
      './',
      './index.html',
      ...assets,
      './manifest.webmanifest',
      './app-icon.svg',
      './logo.png',
    ]

    this.emitFile({
      type: 'asset',
      fileName: 'sw.js',
      source: `
const CACHE_PREFIX = 'scp-retirement-basra-'
const CACHE_NAME = CACHE_PREFIX + 'v2'
const APP_SHELL = ${JSON.stringify(appShell)}

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME)
      .then((cache) => cache.addAll(APP_SHELL.map((asset) => new URL(asset, self.registration.scope))))
      .then(() => self.skipWaiting()),
  )
})

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys()
      .then((keys) => Promise.all(keys
        .filter((key) => key.startsWith(CACHE_PREFIX) && key !== CACHE_NAME)
        .map((key) => caches.delete(key))))
      .then(() => self.clients.claim()),
  )
})

self.addEventListener('fetch', (event) => {
  const request = event.request
  const url = new URL(request.url)
  if (request.method !== 'GET' || url.origin !== self.location.origin) return

  if (request.mode === 'navigate') {
    event.respondWith(
      fetch(request).catch(() => caches.match(new URL('./index.html', self.registration.scope))),
    )
    return
  }

  event.respondWith(
    caches.match(request).then((cached) => cached || fetch(request).then((response) => {
      if (response.ok) {
        const copy = response.clone()
        caches.open(CACHE_NAME).then((cache) => cache.put(request, copy))
      }
      return response
    })),
  )
})
`,
    })
  },
  closeBundle() {
    rmSync(resolve(process.cwd(), 'dist', 'exports.csv.xlsx'), { force: true })
  },
}

export default defineConfig({
  plugins: [react(), offlineApp],
  base: './',
})