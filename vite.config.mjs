import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

// https://vite.dev
export default defineConfig({
  plugins: [react()],
  base: './', // relative asset paths so the build also loads from file:// (Electron) and the Capacitor webview
})
