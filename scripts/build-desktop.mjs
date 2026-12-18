import { spawn } from 'child_process';
import esbuild from 'esbuild';
import path from 'path';
import { fileURLToPath } from 'url';
import { build as viteBuild } from 'vite';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const rootDir = path.resolve(__dirname, '..');

const args = new Set(process.argv.slice(2));
const shouldLaunch = args.has('--launch');
const shouldPackage = args.has('--package');

async function buildAll() {
  console.log('1/3 Building frontend bundle (dist/)...');
  await viteBuild({ root: rootDir });

  console.log('2/3 Bundling Electron main & preload (dist-electron/)...');
  await esbuild.build({
    entryPoints: [path.join(rootDir, 'electron', 'main.ts')],
    bundle: true,
    platform: 'node',
    target: 'node20',
    format: 'cjs',
    outfile: path.join(rootDir, 'dist-electron', 'main.cjs'),
    external: [
      'electron',
      'exceljs',
      'xlsx',
      'pdfjs-dist',
      'express',
      'multer',
      '@google/genai',
      'dotenv',
      'vite',
    ],
    sourcemap: false,
  });

  await esbuild.build({
    entryPoints: [path.join(rootDir, 'electron', 'preload.ts')],
    bundle: true,
    platform: 'node',
    target: 'node20',
    format: 'cjs',
    outfile: path.join(rootDir, 'dist-electron', 'preload.cjs'),
    external: ['electron'],
    sourcemap: false,
  });

  console.log('Desktop bundle ready in dist/ and dist-electron/.');
}

function runNodeScript(scriptPath, scriptArgs = []) {
  return new Promise((resolve, reject) => {
    const child = spawn(process.execPath, [scriptPath, ...scriptArgs], {
      cwd: rootDir,
      stdio: 'inherit',
    });
    child.on('exit', (code) => {
      if (code === 0) resolve();
      else reject(new Error(`Process exited with code ${code}`));
    });
    child.on('error', reject);
  });
}

async function main() {
  await buildAll();

  if (shouldLaunch) {
    console.log('3/3 Launching Electron desktop app...');
    await runNodeScript(path.join(rootDir, 'node_modules', 'electron', 'cli.js'), [
      path.join(rootDir, 'dist-electron', 'main.cjs'),
    ]);
  } else if (shouldPackage) {
    console.log('3/3 Packaging Windows desktop executable (release/)...');
    await runNodeScript(path.join(rootDir, 'node_modules', 'electron-builder', 'cli.js'), [
      '--win',
    ]);
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
