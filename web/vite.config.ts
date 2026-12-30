import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'

export default defineConfig({
  base: '/ot-soft-web/',
  plugins: [react()],
  build: { target: 'es2022' },
  // The engine worker is started with `{ type: 'module' }` (src/wasm.ts).
  worker: { format: 'es' },
})
