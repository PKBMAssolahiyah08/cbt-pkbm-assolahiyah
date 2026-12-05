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

module.exports = { resolveGasApiUrl };
