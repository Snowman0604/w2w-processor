import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import { w2wDevApi } from './server/devPlugin.js'

export default defineConfig({
  plugins: [react(), w2wDevApi()],
  build: {
    rollupOptions: {
      // Two independent pages: the processor (index.html) and the live API page (live.html)
      input: { main: 'index.html', live: 'live.html' },
    },
  },
})
