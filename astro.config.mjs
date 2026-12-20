import { defineConfig } from 'astro/config';
import sitemap from '@astrojs/sitemap';
export default defineConfig({ site: 'https://tools.dattatraydagale.com', integrations: [sitemap()], vite: { worker: { format: 'es' } } });
