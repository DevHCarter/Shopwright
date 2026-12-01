import { rmSync } from 'node:fs'
import { resolve } from 'node:path'
import { defineConfig, type Plugin } from 'vite'
import react from '@vitejs/plugin-react'

/**
 * item-text.json holds copyrighted book descriptions. It exists only on local machines (it's
 * gitignored) and is fine for `npm run dev`, but it must never be deployed. Vite copies all of
 * public/ into dist/, so delete it from the build output — whatever machine builds it.
 */
function stripItemText(): Plugin {
  let outDir = 'dist'
  return {
    name: 'shopwright:strip-item-text',
    apply: 'build',
    configResolved(config) {
      outDir = resolve(config.root, config.build.outDir)
    },
    closeBundle() {
      rmSync(resolve(outDir, 'data/item-text.json'), { force: true })
    },
  }
}

// https://vite.dev/config/
export default defineConfig({
  plugins: [react(), stripItemText()],
})
