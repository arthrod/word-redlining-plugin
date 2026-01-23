#!/usr/bin/env node
/**
 * Generate production manifest with your Cloudflare Pages URL
 * Usage: node scripts/generate-production-manifest.js https://your-site.pages.dev
 */

import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const projectRoot = path.resolve(__dirname, '..');

const baseUrl = process.argv[2];

if (!baseUrl) {
  console.error('Usage: node scripts/generate-production-manifest.js <BASE_URL>');
  console.error('Example: node scripts/generate-production-manifest.js https://word-redlining.pages.dev');
  process.exit(1);
}

// Remove trailing slash if present
const cleanUrl = baseUrl.replace(/\/$/, '');

// Read template
const templatePath = path.join(projectRoot, 'manifest.production.xml');
const template = fs.readFileSync(templatePath, 'utf8');

// Replace placeholder
const manifest = template.replace(/__BASE_URL__/g, cleanUrl);

// Write to dist folder
const distPath = path.join(projectRoot, 'dist');
if (!fs.existsSync(distPath)) {
  fs.mkdirSync(distPath, { recursive: true });
}

const outputPath = path.join(distPath, 'manifest.xml');
fs.writeFileSync(outputPath, manifest, 'utf8');

console.log(`Generated manifest at: ${outputPath}`);
console.log(`Base URL: ${cleanUrl}`);
console.log('');
console.log('Next steps:');
console.log('1. Download dist/manifest.xml');
console.log('2. Sideload it in Word (see README for instructions)');
