import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const SCRIPT_DIR = path.dirname(fileURLToPath(import.meta.url));
const ROOT_DIR = path.resolve(SCRIPT_DIR, '..');
const CHECK_ONLY = process.argv.includes('--check');

function readJson(relPath) {
  const fullPath = path.join(ROOT_DIR, relPath);
  return JSON.parse(fs.readFileSync(fullPath, 'utf8'));
}

const rootPkg = readJson('package.json');
const version = String(rootPkg.version ?? '').trim();

if (!/^\d+\.\d+\.\d+$/.test(version)) {
  console.error(`Invalid root package.json version "${version}". Expected X.Y.Z.`);
  process.exit(1);
}

const version4 = `${version}.0`;
const drifted = [];

function syncFile(relPath, transform) {
  const fullPath = path.join(ROOT_DIR, relPath);
  const original = fs.readFileSync(fullPath, 'utf8');
  const next = transform(original);
  if (next !== original) {
    if (CHECK_ONLY) {
      drifted.push(relPath);
    } else {
      fs.writeFileSync(fullPath, next, 'utf8');
      console.log(`[version:sync] updated ${relPath} -> ${version}`);
    }
  }
}

for (const pkgRel of [
  'packages/shared/package.json',
  'apps/bridge/package.json',
  'apps/addin/package.json',
]) {
  syncFile(pkgRel, (raw) => {
    const parsed = JSON.parse(raw);
    parsed.version = version;
    if (parsed.dependencies && typeof parsed.dependencies['@antigravity-office/shared'] === 'string') {
      parsed.dependencies['@antigravity-office/shared'] = version;
    }
    if (parsed.devDependencies && typeof parsed.devDependencies['@antigravity-office/shared'] === 'string') {
      parsed.devDependencies['@antigravity-office/shared'] = version;
    }
    const eol = raw.includes('\r\n') ? '\r\n' : '\n';
    const trailingNewline = raw.endsWith('\n') ? eol : '';
    return JSON.stringify(parsed, null, 2).replace(/\n/g, eol) + trailingNewline;
  });
}

syncFile('packages/shared/src/version.ts', (raw) =>
  raw.replace(/export const APP_VERSION = '[^']+';/, `export const APP_VERSION = '${version}';`),
);

syncFile('apps/addin/manifest.xml', (raw) =>
  raw.replace(/<Version>[^<]+<\/Version>/, `<Version>${version4}</Version>`),
);

syncFile('apps/tray-win/AntigravityOffice.cs', (raw) =>
  raw
    .replace(/\[assembly: AssemblyVersion\("[^"]+"\)\]/, `[assembly: AssemblyVersion("${version4}")]`)
    .replace(
      /\[assembly: AssemblyFileVersion\("[^"]+"\)\]/,
      `[assembly: AssemblyFileVersion("${version4}")]`,
    )
    .replace(/private const string AppVersion = "[^"]+";/, `private const string AppVersion = "${version}";`),
);

syncFile('apps/tray-win/AntigravityOfficeInstaller.cs', (raw) =>
  raw
    .replace(/\[assembly: AssemblyVersion\("[^"]+"\)\]/, `[assembly: AssemblyVersion("${version4}")]`)
    .replace(
      /\[assembly: AssemblyFileVersion\("[^"]+"\)\]/,
      `[assembly: AssemblyFileVersion("${version4}")]`,
    )
    .replace(/private const string AppVersion = "[^"]+";/, `private const string AppVersion = "${version}";`),
);

syncFile('apps/office-com/OfficeComInterfaces.cs', (raw) =>
  raw
    .replace(/\[assembly: AssemblyVersion\("[^"]+"\)\]/, `[assembly: AssemblyVersion("${version4}")]`)
    .replace(
      /\[assembly: AssemblyFileVersion\("[^"]+"\)\]/,
      `[assembly: AssemblyFileVersion("${version4}")]`,
    ),
);

syncFile('apps/office-com/TaskPaneHost.cs', (raw) =>
  raw.replace(/(" version: \\")[^\\]+(\\")/, `$1${version}$2`),
);

if (CHECK_ONLY) {
  if (drifted.length > 0) {
    console.error(`[version:check] Version drift detected (expected ${version}):`);
    for (const item of drifted) {
      console.error(`  - ${item}`);
    }
    console.error('Run "npm run version:sync" to synchronize.');
    process.exit(1);
  }
  console.log(`[version:check] All versioned files match ${version}.`);
} else {
  console.log(`[version:sync] Complete (${version}).`);
}
