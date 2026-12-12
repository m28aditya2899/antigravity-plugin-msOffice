import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { getConfigDir } from './config.js';

export interface TlsMaterials {
  cert: Buffer;
  key: Buffer;
  source: string;
}

export function findLocalTlsMaterials(configDir = getConfigDir()): TlsMaterials | null {
  const candidates: Array<{ certPath: string; keyPath: string; source: string }> = [];

  if (process.env.ANTIGRAVITY_OFFICE_CERT && process.env.ANTIGRAVITY_OFFICE_KEY) {
    candidates.push({
      certPath: process.env.ANTIGRAVITY_OFFICE_CERT,
      keyPath: process.env.ANTIGRAVITY_OFFICE_KEY,
      source: 'env',
    });
  }

  candidates.push({
    certPath: path.join(configDir, 'certs', 'localhost.crt'),
    keyPath: path.join(configDir, 'certs', 'localhost.key'),
    source: 'app-data',
  });

  const devCertDir = path.join(os.homedir(), '.office-addin-dev-certs');
  candidates.push({
    certPath: path.join(devCertDir, 'localhost.crt'),
    keyPath: path.join(devCertDir, 'localhost.key'),
    source: 'office-addin-dev-certs',
  });

  for (const item of candidates) {
    if (fs.existsSync(item.certPath) && fs.existsSync(item.keyPath)) {
      return {
        cert: fs.readFileSync(item.certPath),
        key: fs.readFileSync(item.keyPath),
        source: item.source,
      };
    }
  }

  return null;
}
