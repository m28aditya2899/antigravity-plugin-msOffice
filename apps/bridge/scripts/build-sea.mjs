import { execFileSync, spawnSync } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import * as esbuild from 'esbuild';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const bridgeDir = path.resolve(__dirname, '..');
const rootDir = path.resolve(bridgeDir, '../..');
const distSeaDir = path.join(bridgeDir, 'dist-sea');

const bundlePath = path.join(distSeaDir, 'bridge.cjs');
const seaConfigPath = path.join(distSeaDir, 'sea-config.json');
const seaBlobPath = path.join(distSeaDir, 'sea-prep.blob');
const outputExePath = path.join(distSeaDir, 'AntigravityBridge.exe');

function stripPeSignature(filePath) {
  let buf = fs.readFileSync(filePath);
  if (buf.length < 0x40 || buf.readUInt16LE(0) !== 0x5a4d) {
    throw new Error('Target binary is not a valid PE executable.');
  }
  const peOffset = buf.readUInt32LE(0x3c);
  if (buf.toString('ascii', peOffset, peOffset + 4) !== 'PE\0\0') {
    throw new Error('Missing PE header signature.');
  }
  const optionalHeaderOffset = peOffset + 24;
  const optionalMagic = buf.readUInt16LE(optionalHeaderOffset);
  if (optionalMagic !== 0x20b) {
    throw new Error(`Expected PE32+ optional header (0x20b), got 0x${optionalMagic.toString(16)}`);
  }

  // Zero PE CheckSum field (offset +64 in PE32+ optional header)
  buf.writeUInt32LE(0, optionalHeaderOffset + 64);

  // Security Data Directory is index 4: 96 bytes data dir start + 4 * 8 bytes = +144 in PE32+ optional header
  const securityEntryOffset = optionalHeaderOffset + 144;
  const certOffset = buf.readUInt32LE(securityEntryOffset);
  const certSize = buf.readUInt32LE(securityEntryOffset + 4);
  if (certOffset > 0 && certSize > 0) {
    buf.writeUInt32LE(0, securityEntryOffset);
    buf.writeUInt32LE(0, securityEntryOffset + 4);
    if (certOffset + certSize === buf.length) {
      buf = buf.subarray(0, certOffset);
    }
  }
  fs.writeFileSync(filePath, buf);
}

async function main() {
  fs.mkdirSync(distSeaDir, { recursive: true });

  console.log('[build-sea] Bundling apps/bridge with esbuild...');
  await esbuild.build({
    entryPoints: [path.join(bridgeDir, 'src', 'index.ts')],
    bundle: true,
    platform: 'node',
    format: 'cjs',
    target: 'node22',
    minify: true,
    outfile: bundlePath,
    external: ['bufferutil', 'utf-8-validate'],
    define: {
      'import.meta.url': 'undefined',
    },
    logLevel: 'info',
  });

  const seaConfig = {
    main: bundlePath,
    output: seaBlobPath,
    disableExperimentalSEAWarning: true,
    useSnapshot: false,
    useCodeCache: true,
  };
  fs.writeFileSync(seaConfigPath, JSON.stringify(seaConfig, null, 2), 'utf8');

  console.log('[build-sea] Generating SEA blob...');
  execFileSync(process.execPath, ['--experimental-sea-config', seaConfigPath], {
    stdio: 'inherit',
  });

  console.log('[build-sea] Copying Node runtime and stripping signature...');
  fs.copyFileSync(process.execPath, outputExePath);
  stripPeSignature(outputExePath);

  console.log('[build-sea] Injecting NODE_SEA_BLOB via postject...');
  const postjectCli = path.join(rootDir, 'node_modules', 'postject', 'dist', 'cli.js');
  execFileSync(
    process.execPath,
    [
      postjectCli,
      outputExePath,
      'NODE_SEA_BLOB',
      seaBlobPath,
      '--sentinel-fuse',
      'NODE_SEA_FUSE_fce680ab2cc467b6e072b8b5df1996b2',
      '--overwrite',
    ],
    { stdio: 'inherit' },
  );

  console.log('[build-sea] Verifying standalone executable (--mcp initialize)...');
  const probe = spawnSync(
    outputExePath,
    ['--mcp'],
    {
      input: '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{}}\n',
      encoding: 'utf8',
      timeout: 5000,
    },
  );
  if (probe.status !== 0 || !probe.stdout.includes('antigravity-office-mcp')) {
    throw new Error(
      `SEA verification failed (status=${probe.status}): stdout=${probe.stdout} stderr=${probe.stderr}`,
    );
  }

  const stat = fs.statSync(outputExePath);
  console.log(
    `[build-sea] Built standalone ${outputExePath} (${(stat.size / (1024 * 1024)).toFixed(1)} MB)`,
  );
}

main().catch((err) => {
  console.error('[build-sea] Failed:', err);
  process.exit(1);
});
