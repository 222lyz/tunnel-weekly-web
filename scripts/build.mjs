import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { createRequire } from 'node:module';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT = path.resolve(__dirname, '..');

// Allow resolving esbuild/jszip from local node_modules OR NODE_PATH
const require = createRequire(import.meta.url);
const esbuild = require('esbuild');

async function build() {
  const nodePathDirs = (process.env.NODE_PATH || '')
    .split(path.delimiter)
    .filter(Boolean);

  const result = await esbuild.build({
    entryPoints: [path.join(ROOT, 'src', 'app.js')],
    bundle: true,
    minify: true,
    format: 'iife',
    target: ['es2020', 'safari14', 'chrome90'],
    nodePaths: nodePathDirs,
    write: false,
    define: {
      'process.env.NODE_ENV': '"production"',
      global: 'window',
    },
  });

  const jsCode = result.outputFiles[0].text;
  const cssCode = await fs.readFile(path.join(ROOT, 'src', 'styles.css'), 'utf-8');
  const template = await fs.readFile(path.join(ROOT, 'src', 'template.html'), 'utf-8');

  const safeJs = jsCode.replace(/<\/script>/gi, '<\\/script>');
  const safeCss = cssCode.replace(/<\/style>/gi, '<\\/style>');

  const html = template
    .replace('/*__INLINE_CSS__*/', () => safeCss)
    .replace('/*__INLINE_JS__*/', () => safeJs);

  const outPath = path.join(ROOT, 'index.html');
  await fs.writeFile(outPath, html, 'utf-8');
  const kb = (Buffer.byteLength(html, 'utf-8') / 1024).toFixed(1);
  console.log(`Built ${outPath} (${kb} KB)`);
}

build().catch((err) => {
  console.error(err);
  process.exit(1);
});
