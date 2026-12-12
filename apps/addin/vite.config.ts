import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import react from '@vitejs/plugin-react';
import { defineConfig } from 'vite';

function loadDevHttps() {
  const localAppData =
    process.env.LOCALAPPDATA ?? path.join(os.homedir(), 'AppData', 'Local');
  const candidates = [
    {
      cert: path.join(localAppData, 'AntigravityOffice', 'certs', 'localhost.crt'),
      key: path.join(localAppData, 'AntigravityOffice', 'certs', 'localhost.key'),
    },
    {
      cert: path.join(os.homedir(), '.office-addin-dev-certs', 'localhost.crt'),
      key: path.join(os.homedir(), '.office-addin-dev-certs', 'localhost.key'),
    },
  ];
  for (const c of candidates) {
    if (fs.existsSync(c.cert) && fs.existsSync(c.key)) {
      return {
        cert: fs.readFileSync(c.cert),
        key: fs.readFileSync(c.key),
      };
    }
  }
  return undefined;
}

export default defineConfig({
  plugins: [react()],
  base: './',
  server: {
    host: 'localhost',
    port: 3000,
    https: loadDevHttps(),
  },
  build: {
    outDir: 'dist',
    sourcemap: true,
  },
});
