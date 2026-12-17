import { defineConfig } from 'vite';

export default defineConfig({
  // The deployed dashboard is currently a single root-level index.html.
  // Keep the existing entry point unchanged while enabling local development.
  base: '/',
});
