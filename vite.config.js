import { defineConfig } from 'vite';

export default defineConfig({
  // GitHub Pages serves the app below /pptx-web/. The self-hosted server
  // (Dockerfile) builds with VITE_BASE=/ so /p/<slug> links can load assets.
  base: process.env.VITE_BASE || '/pptx-web/',
  build: {
    // The renderer is already isolated behind a dynamic import.
    chunkSizeWarningLimit: 1600,
  },
});
