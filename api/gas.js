const fs = require('fs');
const path = require('path');

function resolveGasApiUrl() {
  const fromEnv = (process.env.GAS_API_URL || '').trim();
  if (fromEnv) return fromEnv;

  const cfgPath = path.join(process.cwd(), 'gas-config.json');
  if (fs.existsSync(cfgPath)) {
    try {
      const cfg = JSON.parse(fs.readFileSync(cfgPath, 'utf8'));
      if (cfg && typeof cfg.gasApiUrl === 'string' && cfg.gasApiUrl.trim()) {
        return cfg.gasApiUrl.trim();
      }
    } catch (err) {
      return '';
    }
  }
  return '';
}

function readRawRequestBody(req) {
  return new Promise(function (resolve, reject) {
    if (req.body !== undefined && req.body !== null) {
      if (typeof req.body === 'string') {
        try {
          return resolve(req.body.trim() ? JSON.parse(req.body) : {});
        } catch (err) {
          return reject(new Error('Format JSON permintaan tidak valid.'));
        }
      }
      if (Buffer.isBuffer(req.body)) {
        try {
          const text = req.body.toString('utf8').trim();
          return resolve(text ? JSON.parse(text) : {});
        } catch (err) {
          return reject(new Error('Format JSON buffer permintaan tidak valid.'));
        }
      }
      if (typeof req.body === 'object') {
        return resolve(req.body);
      }
    }

    let raw = '';
    req.on('data', function (chunk) {
      raw += chunk;
    });
    req.on('end', function () {
      try {
        const trimmed = String(raw || '').trim();
        resolve(trimmed ? JSON.parse(trimmed) : {});
      } catch (err) {
        reject(new Error('Format body JSON permintaan tidak valid.'));
      }
    });
    req.on('error', function (err) {
      reject(err);
    });
  });
}

function sendJson(res, statusCode, objOrString) {
  const payload = typeof objOrString === 'string' ? objOrString : JSON.stringify(objOrString);
  res.statusCode = statusCode;
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
  res.setHeader('Cache-Control', 'no-store');
  res.end(payload);
}

function diagnoseHtmlResponseFromGas(rawText, finalUrl, httpStatus) {
  const urlLower = String(finalUrl || '').toLowerCase();
  const textSample = String(rawText || '');

  if (urlLower.indexOf('accounts.google.com') !== -1 || /ServiceLogin|Sign in - Google Accounts/i.test(textSample)) {
    return 'Akses Google Apps Script belum terbuka untuk umum. Buka editor Apps Script > Deploy > Kelola deployment > Edit > ubah "Yang memiliki akses" menjadi "Siapa saja (Anyone)".';
  }
  if (/Script function not found:\s*doPost/i.test(textSample)) {
    return 'Fungsi doPost() belum aktif di URL /exec Anda. Salin code.gs terbaru ke editor Apps Script, Save, lalu klik Deploy > Kelola deployment > Edit > Versi baru > Deploy.';
  }
  if (/serverHydratedSettings|view-role|Asesmen Sumatif/i.test(textSample)) {
    return 'Google Apps Script mengembalikan halaman HTML UI lama (versi deployment /exec belum diperbarui ke Revisi 29). Klik Deploy > Kelola deployment > Edit > Versi baru > Deploy.';
  }
  return 'Google Apps Script mengembalikan respons HTML (HTTP ' + httpStatus + '). Pastikan code.gs terbaru sudah di-Deploy Versi Baru dengan akses "Siapa saja (Anyone)" dan URL GAS_API_URL berakhiran /exec.';
}

module.exports = async function handler(req, res) {
  if (req.method === 'OPTIONS') {
    res.statusCode = 204;
    res.end();
    return;
  }

  const gasUrl = resolveGasApiUrl();
  if (!gasUrl || gasUrl.indexOf('GANTI_DENGAN_ID_DEPLOYMENT_ANDA') !== -1 || !/^https:\/\/script\.google\.com\/macros\//i.test(gasUrl)) {
    return sendJson(res, 500, {
      status: 'error',
      message: 'Environment Variable GAS_API_URL belum diisi atau format URL /exec Google Apps Script di pengaturan Vercel tidak valid.'
    });
  }

  const controller = typeof AbortController === 'function' ? new AbortController() : null;
  const timeoutTimer = controller
    ? setTimeout(function () {
        try { controller.abort(); } catch (e) { }
      }, 55000)
    : null;

  try {
    if (req.method === 'GET') {
      const checkUrl = gasUrl + (gasUrl.indexOf('?') === -1 ? '?' : '&') + 'mode=api';
      const getOpts = {
        method: 'GET',
        redirect: 'follow'
      };
      if (controller) getOpts.signal = controller.signal;

      const gasResp = await fetch(checkUrl, getOpts);
      if (timeoutTimer) clearTimeout(timeoutTimer);

      const rawText = await gasResp.text();
      const trimmed = String(rawText || '').trim();
      if (!trimmed || trimmed.charAt(0) === '<') {
        return sendJson(res, 502, {
          status: 'error',
          message: diagnoseHtmlResponseFromGas(trimmed, gasResp.url, gasResp.status)
        });
      }
      return sendJson(res, 200, trimmed);
    }

    if (req.method !== 'POST') {
      if (timeoutTimer) clearTimeout(timeoutTimer);
      return sendJson(res, 405, {
        status: 'error',
        message: 'Metode HTTP tidak diizinkan. Gunakan POST.'
      });
    }

    const bodyObj = await readRawRequestBody(req);
    const action = bodyObj && bodyObj.action ? String(bodyObj.action).trim() : '';
    const args = bodyObj && Array.isArray(bodyObj.args) ? bodyObj.args : [];

    if (!action) {
      if (timeoutTimer) clearTimeout(timeoutTimer);
      return sendJson(res, 400, {
        status: 'error',
        message: 'Parameter action API kosong.'
      });
    }

    const postOpts = {
      method: 'POST',
      redirect: 'follow',
      headers: {
        'Content-Type': 'text/plain;charset=utf-8'
      },
      body: JSON.stringify({
        action: action,
        args: args
      })
    };
    if (controller) postOpts.signal = controller.signal;

    const gasResp = await fetch(gasUrl, postOpts);
    if (timeoutTimer) clearTimeout(timeoutTimer);

    const rawText = await gasResp.text();
    const trimmed = String(rawText || '').trim();

    if (!trimmed) {
      return sendJson(res, 502, {
        status: 'error',
        message: 'Respons dari server Google Apps Script kosong (HTTP ' + gasResp.status + ').'
      });
    }

    if (trimmed.charAt(0) === '<') {
      return sendJson(res, 502, {
        status: 'error',
        message: diagnoseHtmlResponseFromGas(trimmed, gasResp.url, gasResp.status)
      });
    }

    return sendJson(res, 200, trimmed);
  } catch (err) {
    if (timeoutTimer) clearTimeout(timeoutTimer);
    const msg = err && err.name === 'AbortError'
      ? 'Koneksi ke Google Apps Script melewati batas waktu (55 detik). Silakan coba ulangi.'
      : ('Gagal meneruskan permintaan ke Google Apps Script: ' + (err && err.message ? err.message : String(err)));
    return sendJson(res, 502, {
      status: 'error',
      message: msg
    });
  }
};
