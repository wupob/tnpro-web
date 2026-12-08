// Đóng gói add-in vào thư mục dist/. Dùng: node build.mjs [--serve] [--url=https://ten-mien/duong-dan/]
import * as esbuild from 'esbuild';
import { cpSync, mkdirSync, readFileSync, writeFileSync, existsSync } from 'node:fs';

const args = process.argv.slice(2);
const serve = args.includes('--serve');
const urlArg = args.find((a) => a.startsWith('--url='));
const outdir = 'dist';
mkdirSync(outdir, { recursive: true });

const opts = {
  entryPoints: ['src/taskpane.js'],
  bundle: true,
  format: 'iife',
  target: ['es2019'],
  outfile: `${outdir}/taskpane.js`,
  minify: !serve,
  sourcemap: serve,
  logLevel: 'info',
};

function copyStatic() {
  cpSync('src/taskpane.html', `${outdir}/taskpane.html`);
  cpSync('src/taskpane.css', `${outdir}/taskpane.css`);
  cpSync('assets', `${outdir}/assets`, { recursive: true });
  if (!urlArg && existsSync('data/nganhang-toan12.json')) {
    mkdirSync(`${outdir}/data`, { recursive: true });
    cpSync('data/nganhang-toan12.json', `${outdir}/data/nganhang-toan12.json`);
  }
  // Manifest cho bản triển khai lên máy chủ HTTPS (GitHub Pages, ...)
  if (urlArg) {
    const base = urlArg.slice(6).replace(/\/?$/, '/');
    const m = readFileSync('manifest.xml', 'utf8').replaceAll('https://localhost:3000/', base).replace('<AppDomain>https://localhost:3000</AppDomain>', '<AppDomain>' + new URL(base).origin + '</AppDomain>');
    writeFileSync(`${outdir}/manifest.xml`, m);
    console.log('Đã tạo dist/manifest.xml cho', base);
  }
}

copyStatic();
if (serve) {
  const devCerts = await import('office-addin-dev-certs');
  const https = await devCerts.getHttpsServerOptions();
  const ctx = await esbuild.context(opts);
  await ctx.watch();
  const port = Number(process.env.npm_package_config_dev_server_port || 3000);
  await ctx.serve({ servedir: outdir, port, keyfile: undefined, certfile: undefined, ...writeCerts(https) });
  console.log(`Đang phục vụ https://localhost:${port}/taskpane.html`);
} else {
  await esbuild.build(opts);
}

function writeCerts(https) {
  mkdirSync('.certs', { recursive: true });
  writeFileSync('.certs/key.pem', https.key);
  writeFileSync('.certs/cert.pem', https.cert);
  return { keyfile: '.certs/key.pem', certfile: '.certs/cert.pem' };
}
