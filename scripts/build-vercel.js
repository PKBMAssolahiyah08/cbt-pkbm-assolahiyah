const fs = require('fs');
const path = require('path');

const ROOT_DIR = path.resolve(__dirname, '..');
const DIST_DIR = path.join(ROOT_DIR, 'dist');

function readTextFile(relPath) {
  return fs.readFileSync(path.join(ROOT_DIR, relPath), 'utf8');
}

function writeTextFile(relPath, content) {
  const fullPath = path.join(DIST_DIR, relPath);
  fs.mkdirSync(path.dirname(fullPath), { recursive: true });
  fs.writeFileSync(fullPath, content, 'utf8');
}

function stripOuterWrapperTag(content, tagName) {
  const openRe = new RegExp('^\\s*<' + tagName + '\\b[^>]*>\\r?\\n?', 'i');
  const closeRe = new RegExp('\\r?\\n?\\s*</' + tagName + '>\\s*$', 'i');
  return String(content || '').replace(openRe, '').replace(closeRe, '');
}

function resolveGasApiUrl() {
  const fromEnv = (process.env.GAS_API_URL || '').trim();
  if (fromEnv) return fromEnv;

  const cfgPath = path.join(ROOT_DIR, 'gas-config.json');
  if (fs.existsSync(cfgPath)) {
    try {
      const cfg = JSON.parse(fs.readFileSync(cfgPath, 'utf8'));
      if (cfg && typeof cfg.gasApiUrl === 'string' && cfg.gasApiUrl.trim()) {
        return cfg.gasApiUrl.trim();
      }
    } catch (err) {
      throw new Error('Gagal membaca gas-config.json: ' + err.message);
    }
  }
  return '';
}

function buildVercelDist() {
  if (fs.existsSync(DIST_DIR)) {
    fs.rmSync(DIST_DIR, { recursive: true, force: true });
  }
  fs.mkdirSync(DIST_DIR, { recursive: true });

  const gasApiUrl = resolveGasApiUrl();
  writeTextFile(
    'config.js',
    '// Konfigurasi Endpoint API Vercel Serverless Proxy (GAS_API_URL disimpan aman di server)\n' +
      'window.CBT_USE_VERCEL_PROXY = true;\n' +
      'window.CBT_GAS_API_URL = "";\n'
  );

  const cssContent = stripOuterWrapperTag(readTextFile('css.html'), 'style');
  writeTextFile('styles.css', cssContent);

  const jsModules = [
    { src: 'js-main.html', out: 'js-main.js' },
    { src: 'js-admin.html', out: 'js-admin.js' },
    { src: 'js-guru.html', out: 'js-guru.js' },
    { src: 'js-siswa.html', out: 'js-siswa.js' }
  ];

  jsModules.forEach(function (mod) {
    const jsContent = stripOuterWrapperTag(readTextFile(mod.src), 'script');
    writeTextFile(mod.out, jsContent);
  });

  let indexHtml = readTextFile('index.html');
  indexHtml = indexHtml.replace(
    /<meta\s+name=["']viewport["']\s+content=["'][^"']*["']\s*>/i,
    '<meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover, interactive-widget=resizes-content">'
  );
  indexHtml = indexHtml.replace(
    /<\?!=\s*include\(['"]css['"]\);\s*\?>/g,
    '<link rel="stylesheet" href="./styles.css">'
  );
  indexHtml = indexHtml.replace(
    /<\?!=\s*initialSystemSettingsJson\s*\?>/g,
    'null'
  );
  indexHtml = indexHtml.replace(
    /<\?!=\s*include\(['"]js-main['"]\);\s*\?>/g,
    '<script src="./config.js"></script>\n    <script src="./js-main.js"></script>'
  );
  indexHtml = indexHtml.replace(
    /<\?!=\s*include\(['"]js-admin['"]\);\s*\?>/g,
    '<script src="./js-admin.js"></script>'
  );
  indexHtml = indexHtml.replace(
    /<\?!=\s*include\(['"]js-guru['"]\);\s*\?>/g,
    '<script src="./js-guru.js"></script>'
  );
  indexHtml = indexHtml.replace(
    /<\?!=\s*include\(['"]js-siswa['"]\);\s*\?>/g,
    '<script src="./js-siswa.js"></script>'
  );

  if (/<\?!?\s*=/.test(indexHtml)) {
    throw new Error('Ditemukan scriptlet GAS yang belum terkonversi pada dist/index.html.');
  }

  writeTextFile('index.html', indexHtml);

  console.log('[Vercel Build] Sukses membuat output statis di folder dist/');
  console.log('[Vercel Build] GAS_API_URL:', gasApiUrl ? 'TERPASANG' : 'BELUM DIISI (set di Vercel Environment Variables / gas-config.json)');
}

buildVercelDist();
