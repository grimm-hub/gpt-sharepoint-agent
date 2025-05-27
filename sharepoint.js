const axios = require('axios');
const path = require('path');
const { extractText } = require('./extractors');
const { loadCache, saveCache } = require('./cache');

function normalize(str) {
  return str.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
}

async function getAccessToken() {
  const res = await axios.post(
    `https://login.microsoftonline.com/${process.env.AZURE_TENANT_ID}/oauth2/v2.0/token`,
    new URLSearchParams({
      client_id: process.env.AZURE_CLIENT_ID,
      client_secret: process.env.AZURE_CLIENT_SECRET,
      scope: 'https://graph.microsoft.com/.default',
      grant_type: 'client_credentials'
    })
  );
  return res.data.access_token;
}

async function listAllFilesInFolder(token, folderPath) {
  const files = [];

  const res = await axios.get(
    `https://graph.microsoft.com/v1.0/sites/${process.env.SHAREPOINT_SITE_ID}/drive/root:/${folderPath}:/children`,
    { headers: { Authorization: `Bearer ${token}` } }
  );

  for (const item of res.data.value) {
    if (item.folder) {
      const subPath = path.posix.join(folderPath, item.name);
      const subFiles = await listAllFilesInFolder(token, subPath);
      files.push(...subFiles);
    } else if (item.file && !item.name.startsWith('~$')) {
      files.push({
        id: item.id,
        name: item.name,
        path: folderPath + "/" + item.name,
        webUrl: item.webUrl,
        lastModified: item.lastModifiedDateTime
      });
    }
  }

  return files;
}

async function downloadFile(token, fileId) {
  const res = await axios.get(
    `https://graph.microsoft.com/v1.0/sites/${process.env.SHAREPOINT_SITE_ID}/drive/items/${fileId}/content`,
    {
      headers: { Authorization: `Bearer ${token}` },
      responseType: 'arraybuffer'
    }
  );
  return Buffer.from(res.data);
}

async function searchFiles(token, keywords) {
  if (!Array.isArray(keywords)) keywords = [keywords];

  const rootFolder = "Base de connaissance GPT";
  const allFiles = await listAllFilesInFolder(token, rootFolder);
  const matchingFiles = [];

  const cache = loadCache();
  let modified = false;

  for (const file of allFiles) {
    try {
      // 🔴 Fichier problématique ignoré manuellement
      if (file.name === 'Reboot Service IPOCC.docx') {
        console.warn(`⏩ Fichier ignoré manuellement : ${file.name}`);
        continue;
      }

      const cacheKey = file.path;
      const cached = cache[cacheKey];

      if (cached && cached.lastModified === file.lastModified) {
        const match = keywords.some(k =>
          normalize(`${file.name} ${file.path} ${cached.text}`).includes(normalize(k))
        );
        if (match) {
          matchingFiles.push({ ...file, text: cached.text });
        }
        continue;
      }

      const buffer = await downloadFile(token, file.id);
      const text = await extractText(file.name, buffer);
      if (!text || text.trim() === '') continue;

      const match = keywords.some(k =>
        normalize(`${file.name} ${file.path} ${text}`).includes(normalize(k))
      );

      if (match) {
        matchingFiles.push({ ...file, text: text.trim().substring(0, 3000) });
      }

      cache[cacheKey] = {
        lastModified: file.lastModified || new Date().toISOString(),
        text: text.trim().substring(0, 3000)
      };

      modified = true;

    } catch (err) {
      console.warn(`⚠️ Skip ${file.name} : ${err.message}`);
    }
  }

  if (modified) saveCache(cache);
  return matchingFiles;
}

async function searchFilesLite(token, keywords) {
  if (!Array.isArray(keywords)) keywords = [keywords];

  const rootFolder = "Base de connaissance GPT";
  const allFiles = await listAllFilesInFolder(token, rootFolder);
  return allFiles.filter(file =>
    keywords.some(k => normalize(`${file.name} ${file.path}`).includes(normalize(k)))
  );
}

async function uploadDocxToSharePoint(token, fileName, buffer) {
  const folderPath = "Base de connaissance GPT/Créations IA";
  const uploadUrl = `https://graph.microsoft.com/v1.0/sites/${process.env.SHAREPOINT_SITE_ID}/drive/root:/${folderPath}/${fileName}:/content`;

  const res = await axios.put(uploadUrl, buffer, {
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    }
  });

  return res.data.webUrl;
}

module.exports = {
  getAccessToken,
  listAllFilesInFolder,
  downloadFile,
  searchFiles,
  searchFilesLite,
  uploadDocxToSharePoint
};
