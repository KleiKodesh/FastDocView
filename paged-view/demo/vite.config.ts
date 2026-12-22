import { defineConfig } from 'vite'
import { Agent } from 'node:http'
import { fileURLToPath, URL } from 'node:url'

// The paged view's own demo: `npm run dev` here, with the C# dev server (FastDocView.DevServer, port 5188) running.
// FASTDOCVIEW_DEV_URL / PAGED_VIEW_DEMO_PORT let a second rig run beside another.
export default defineConfig({
  root: fileURLToPath(new URL('.', import.meta.url)),
  server: {
    port: Number(process.env.PAGED_VIEW_DEMO_PORT ?? 5190),
    strictPort: true,
    // connections kept: without an agent vite's proxy closes both of its sides after every request, and Windows ran out of ports in a
    // long check (golden live_only 51074413501: ERR_NO_BUFFER_SPACE; before it ERR_CONNECTION_REFUSED, on the baseline too)
    proxy: { '/api': { target: process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188', agent: new Agent({ keepAlive: true }) } },
  },
})
