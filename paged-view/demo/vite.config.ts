import { defineConfig } from 'vite'
import { fileURLToPath, URL } from 'node:url'

// The paged view's own demo: `npm run dev` here, with the C# dev server (FastDocView.DevServer, port 5188) running.
// FASTDOCVIEW_DEV_URL / PAGED_VIEW_DEMO_PORT let a second rig run beside another.
export default defineConfig({
  root: fileURLToPath(new URL('.', import.meta.url)),
  server: {
    // one address, named as such: vite's default is `localhost`, on Windows ::1 alone, where Edge tries 127.0.0.1 as well and a request
    // now and then ends refused (golden live_only 51069497489: the baseline and this branch alike)
    host: '127.0.0.1',
    port: Number(process.env.PAGED_VIEW_DEMO_PORT ?? 5190),
    strictPort: true,
    proxy: { '/api': process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188' },
  },
})
