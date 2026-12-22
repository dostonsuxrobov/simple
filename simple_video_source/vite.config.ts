import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

export default defineConfig({
  plugins: [react()],
  base: './',
  publicDir: 'build',
  server: {
    host: '127.0.0.1',
    port: 5175,
    strictPort: true,
    // The shared theme lives in the launcher's folder; a build bundles it.
    fs: { allow: ['.', '../simple/shared/renderer'] },
  },
  build: {
    target: 'es2022',
  },
})
