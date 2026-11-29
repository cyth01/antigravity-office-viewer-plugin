import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import * as esbuild from 'esbuild';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT = path.resolve(__dirname, '..');

async function build() {
  const result = await esbuild.build({
    entryPoints: [path.join(ROOT, 'src', 'app.js')],
    bundle: true,
    minify: true,
    format: 'iife',
    target: ['es2022', 'chrome114'],
    write: false,
    define: {
      'process.env.NODE_ENV': '"production"',
      global: 'window',
    },
  });

  const jsCode = result.outputFiles[0].text;
  const cssCode = await fs.readFile(path.join(ROOT, 'src', 'styles.css'), 'utf-8');
  const template = await fs.readFile(path.join(ROOT, 'src', 'template.html'), 'utf-8');

  // Avoid accidental </script> or </style> closing tags inside bundled code
  const safeJs = jsCode.replace(/<\/script>/gi, '<\\/script>');
  const safeCss = cssCode.replace(/<\/style>/gi, '<\\/style>');

  const html = template
    .replace('/*__INLINE_CSS__*/', () => safeCss)
    .replace('/*__INLINE_JS__*/', () => safeJs);

  const distDir = path.join(ROOT, 'dist');
  await fs.mkdir(distDir, { recursive: true });
  const outPath = path.join(distDir, 'app.html');
  await fs.writeFile(outPath, html, 'utf-8');

  const bytes = Buffer.byteLength(html, 'utf-8');
  console.log(`Built ${outPath} (${(bytes / 1024 / 1024).toFixed(2)} MiB)`);
  if (bytes > 9.5 * 1024 * 1024) {
    throw new Error(`Bundle exceeds safe MCP App size limit (10 MiB): ${bytes} bytes`);
  }
}

build().catch((err) => {
  console.error(err);
  process.exit(1);
});
