import { createHash } from 'node:crypto'
import { readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { join, relative, resolve } from 'node:path'
import { defineConfig, type Plugin } from 'vite'
import react from '@vitejs/plugin-react'

/**
 * Shopwright ships without item data (copyright): users import their own item list. The
 * locally generated public/data/ files (items.json, item-text.json — `npm run data`) are only
 * for `npm run dev`. Vite copies all of public/ into dist/, so delete them from the build
 * output, whatever machine builds it.
 */
function stripItemData(): Plugin {
  let outDir = 'dist'
  return {
    name: 'shopwright:strip-item-data',
    apply: 'build',
    configResolved(config) {
      outDir = resolve(config.root, config.build.outDir)
    },
    closeBundle: {
      order: 'pre',
      handler() {
        rmSync(resolve(outDir, 'data'), { recursive: true, force: true })
      },
    },
  }
}

/**
 * Offline support: write dist/sw.js, a service worker (a script the browser runs in the
 * background that can answer the page's requests from a local cache). It caches the app
 * shell — the built HTML/JS/CSS/icons — so the installed app opens without a connection.
 * The file list and a version hash are baked in at build time; a new deploy changes the
 * hash, so the browser installs the new worker and drops the old cache.
 */
function serviceWorker(): Plugin {
  let outDir = 'dist'
  return {
    name: 'shopwright:service-worker',
    apply: 'build',
    configResolved(config) {
      outDir = resolve(config.root, config.build.outDir)
    },
    closeBundle: {
      order: 'post',
      handler() {
        const files: string[] = []
        const walk = (dir: string) => {
          for (const e of readdirSync(dir, { withFileTypes: true })) {
            const p = join(dir, e.name)
            if (e.isDirectory()) walk(p)
            else files.push(relative(outDir, p).split('\\').join('/'))
          }
        }
        walk(outDir)
        // Precache everything except the service worker itself and the big sql.js wasm (only
        // used by "Import from desktop Shopwright"; cached the first time it's used instead).
        const precache = files.filter((f) => f !== 'sw.js' && !f.endsWith('.wasm')).sort()
        const hash = createHash('sha256')
        for (const f of precache) hash.update(f).update(readFileSync(join(outDir, f)))
        const version = hash.digest('hex').slice(0, 12)
        const template = readFileSync(resolve(__dirname, 'src/sw-template.js'), 'utf8')
        const urls = precache.map((f) => (f === 'index.html' ? '/' : '/' + f))
        writeFileSync(
          join(outDir, 'sw.js'),
          template.replace('__VERSION__', version).replace('__PRECACHE__', JSON.stringify(urls)),
        )
      },
    },
  }
}

const pkg = JSON.parse(readFileSync(resolve(__dirname, 'package.json'), 'utf8')) as { version: string }
// Cloudflare Workers Builds sets the commit being built; local builds say "local".
const commit = process.env.WORKERS_CI_COMMIT_SHA?.slice(0, 7) ?? 'local'

// https://vite.dev/config/
export default defineConfig({
  plugins: [react(), stripItemData(), serviceWorker()],
  // Shown in App Settings → About (handy in bug reports).
  define: {
    __APP_VERSION__: JSON.stringify(pkg.version),
    __APP_COMMIT__: JSON.stringify(commit),
  },
})
