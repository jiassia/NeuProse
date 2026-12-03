import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'

const TIPTAP_DEDUPE = [
  '@tiptap/core',
  '@tiptap/pm',
  '@tiptap/react',
  '@tiptap/extensions',
  '@tiptap/extension-list',
  '@tiptap/extension-table',
  '@tiptap/extension-image',
  '@tiptap/suggestion',
  '@tiptap/markdown',
  '@tiptap/extension-highlight',
  '@tiptap/extension-code-block',
]

export default defineConfig({
  root: 'src/renderer',
  plugins: [react()],
  resolve: { dedupe: TIPTAP_DEDUPE },
  server: {
    port: Number(process.env.MARKDOWN_DEV_PORT) || 5177,
    strictPort: true,
  },
})
