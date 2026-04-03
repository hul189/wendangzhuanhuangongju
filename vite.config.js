import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react-swc'

export default defineConfig({
  plugins: [react()],
  optimizeDeps: {
    include: ['pdfjs-dist']
  },
  build: {
    rollupOptions: {
      output: {
        manualChunks: {
          react:    ['react', 'react-dom'],
          ui:       ['lucide-react'],
          pdf:      ['pdfjs-dist'],
          docConv:  ['mammoth', 'marked', 'turndown', 'docx'],
          pdfExport:['jspdf', 'html2canvas'],
        }
      }
    }
  }
})
