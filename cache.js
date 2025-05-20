const fs = require('fs');
const path = require('path');

const cacheFile = path.join(__dirname, 'temp/cache.json');

function loadCache() {
  if (!fs.existsSync(cacheFile)) return {};
  try {
    return JSON.parse(fs.readFileSync(cacheFile, 'utf-8'));
  } catch {
    return {};
  }
}

function saveCache(cache) {
  fs.writeFileSync(cacheFile, JSON.stringify(cache, null, 2));
}

module.exports = { loadCache, saveCache };
