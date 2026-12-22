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
    // connections kept: without an agent Vite's proxy closes both of its connections after every request (some 4,000 for a layout of the
    // .docx sample), and on Windows a new one is then refused now and then ("Failed to fetch" in the golden check)
    proxy: { '/api': { target: process.env.FASTDOCVIEW_DEV_URL ?? 'http://127.0.0.1:5188', agent: new Agent({ keepAlive: true }) } },
  },
})
