// Builds the static site into ./docs  (npm run build)
const esbuild = require('esbuild'), fs = require('fs'), path = require('path');
const S = p => path.join(__dirname, 'src', p), D = p => path.join(__dirname, 'docs', p);
const cp = (a, b) => fs.cpSync(a, b, { recursive: true });
(async () => {
  fs.rmSync(D(''), { recursive: true, force: true }); fs.mkdirSync(D(''), { recursive: true });
  await esbuild.build({ entryPoints: [S('web/entry.js')], bundle: true, minify: true, platform: 'browser', format: 'iife', outfile: D('lib.bundle.js'), logLevel: 'warning',
    external: ['canvas', 'fs', 'path', 'http', 'https', 'zlib', 'url', 'os', 'stream', 'util', 'crypto', 'child_process'], define: { 'process.env.NODE_ENV': '"production"', global: 'window' } });
  const app = ['core', 'dashboard', 'master', 'uploads', 'review', 'outputs'].map(n => fs.readFileSync(S(`renderer/js/${n}.js`), 'utf8')).join('\n;\n');
  fs.writeFileSync(D('app.js'), fs.readFileSync(S('web/bridge.js'), 'utf8') + '\n;\n' + app);
  cp(S('lib/report.js'), D('report.js')); cp(S('renderer/styles.css'), D('styles.css')); cp(S('renderer/fonts'), D('fonts')); cp(S('assets'), D('assets')); cp(S('data'), D('data'));
  cp(path.join(__dirname, 'node_modules/pdfjs-dist/legacy/build/pdf.worker.min.js'), D('pdf.worker.min.js'));
  let html = fs.readFileSync(S('renderer/index.html'), 'utf8');
  html = html.replace(/<script src="\.\.\/lib\/report\.js"><\/script>[\s\S]*<\/body>/, '<script src="report.js"></script><script src="lib.bundle.js"></script><script src="app.js"></script>\n</body>')
    .replace("frame-src 'self' about: data: blob:;", "frame-src 'self' about: data: blob:; worker-src 'self' blob:; connect-src 'self';")
    .replace('<meta charset="utf-8">', '<meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><link rel="icon" href="assets/icon.png">');
  fs.writeFileSync(D('index.html'), html); fs.writeFileSync(D('.nojekyll'), '');
  const sz = fs.readdirSync(D('')).map(f => f + ' ' + Math.round(fs.statSync(D(f)).size / 1024) + 'KB').join(' | '); console.log('Built docs/ →', sz);
})().catch(e => { console.error(e); process.exit(1); });
