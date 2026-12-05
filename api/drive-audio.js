const { resolveGasApiUrl } = require('../lib/gas-config');

function isValidDriveFileId(rawId) {
  return /^[a-zA-Z0-9_-]{10,120}$/.test(String(rawId || '').trim());
}

function resolveSafeAudioContentType(rawType) {
  const ct = String(rawType || '').split(';')[0].trim().toLowerCase();
  if (ct.indexOf('audio/') === 0 || ct === 'application/ogg') {
    return ct;
  }
  return 'audio/mpeg';
}

async function tryFetchDirectDriveBinary(urlStr, signal) {
  const resp = await fetch(urlStr, {
    method: 'GET',
    redirect: 'follow',
    signal: signal,
    headers: {
      'User-Agent': 'Mozilla/5.0'
    }
  });
  if (!resp.ok) return null;

  const ct = String(resp.headers.get('content-type') || '').toLowerCase();
  if (!ct || ct.indexOf('text/html') !== -1 || ct.indexOf('application/json') !== -1) {
    return null;
  }

  const arrBuf = await resp.arrayBuffer();
  if (!arrBuf || arrBuf.byteLength === 0) return null;

  return {
    contentType: resolveSafeAudioContentType(ct),
    buffer: Buffer.from(arrBuf)
  };
}

async function tryFetchViaGasBackend(gasUrl, fileId, signal) {
  if (!gasUrl || !/^https:\/\/script\.google\.com\/macros\//i.test(gasUrl)) {
    return null;
  }
  const resp = await fetch(gasUrl, {
    method: 'POST',
    redirect: 'follow',
    signal: signal,
    headers: {
      'Content-Type': 'text/plain;charset=utf-8'
    },
    body: JSON.stringify({
      action: 'getCustomViolationAudioData',
      args: [fileId]
    })
  });
  if (!resp.ok) return null;

  const rawText = String(await resp.text() || '').trim();
  if (!rawText || rawText.charAt(0) !== '{') return null;

  const parsed = JSON.parse(rawText);
  if (!parsed || parsed.status !== 'success' || !parsed.dataUrl) {
    return null;
  }

  const m = String(parsed.dataUrl).match(/^data:([^;]+);base64,(.+)$/i);
  if (!m || !m[2]) return null;

  return {
    contentType: resolveSafeAudioContentType(m[1] || parsed.mimeType),
    buffer: Buffer.from(m[2], 'base64')
  };
}

module.exports = async function handler(req, res) {
  const fileId = (req.query && req.query.id) ? String(req.query.id).trim() : '';
  if (!isValidDriveFileId(fileId)) {
    res.statusCode = 400;
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.end(JSON.stringify({ status: 'error', message: 'ID file audio Google Drive tidak valid.' }));
    return;
  }

  const controller = typeof AbortController === 'function' ? new AbortController() : null;
  const timeoutTimer = controller
    ? setTimeout(function () {
        try { controller.abort(); } catch (e) { }
      }, 25000)
    : null;

  try {
    const signal = controller ? controller.signal : undefined;
    const directCandidates = [
      'https://drive.usercontent.google.com/uc?export=download&confirm=t&id=' + encodeURIComponent(fileId),
      'https://drive.google.com/uc?export=download&id=' + encodeURIComponent(fileId)
    ];

    let audioPayload = null;
    for (let i = 0; i < directCandidates.length; i++) {
      try {
        audioPayload = await tryFetchDirectDriveBinary(directCandidates[i], signal);
        if (audioPayload) break;
      } catch (directErr) { }
    }

    if (!audioPayload) {
      const gasUrl = resolveGasApiUrl();
      audioPayload = await tryFetchViaGasBackend(gasUrl, fileId, signal);
    }

    if (timeoutTimer) clearTimeout(timeoutTimer);

    if (!audioPayload || !audioPayload.buffer || audioPayload.buffer.length === 0) {
      res.statusCode = 404;
      res.setHeader('Content-Type', 'application/json; charset=utf-8');
      res.end(JSON.stringify({ status: 'error', message: 'File audio kustom tidak dapat dimuat dari Google Drive.' }));
      return;
    }

    res.statusCode = 200;
    res.setHeader('Content-Type', audioPayload.contentType);
    res.setHeader('Content-Length', String(audioPayload.buffer.length));
    res.setHeader('Accept-Ranges', 'bytes');
    res.setHeader('Cache-Control', 'public, max-age=3600, s-maxage=3600');
    res.end(audioPayload.buffer);
  } catch (err) {
    if (timeoutTimer) clearTimeout(timeoutTimer);
    res.statusCode = 502;
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.end(JSON.stringify({
      status: 'error',
      message: 'Gagal memuat stream audio: ' + (err && err.message ? err.message : String(err))
    }));
  }
};
