const axios = require('axios');
const path = require('path');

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
    } else if (item.file) {
      files.push({
        id: item.id,
        name: item.name,
        path: folderPath + "/" + item.name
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
  const ALLOWED_EXTENSIONS = ['.docx', '.pdf', '.txt'];
  if (!Array.isArray(keywords)) {
    keywords = [keywords];
  }

  const rootFolder = "Base de connaissance GPT";
  const allFiles = await listAllFilesInFolder(token, rootFolder);

  console.log("📂 Fichiers explorés :", allFiles.length);

  // ➕ Filtrage uniquement sur fichiers utiles
  const candidates = allFiles.filter(file => {
    const ext = path.extname(file.name).toLowerCase();
    if (!ALLOWED_EXTENSIONS.includes(ext)) return false;

    const combined = `${file.name} ${file.path}`;
    return keywords.some(k =>
      normalize(combined).includes(normalize(k))
    );
  });

  console.log(`🔎 ${candidates.length} fichier(s) sélectionné(s) pour extraction`);

  const matchingFiles = [];

  const { extractText } = require('./extractors');

  for (const file of candidates) {
    try {
      const buffer = await downloadFile(token, file.id);
      const text = await extractText(file.name, buffer);
      if (!text || text.trim().length < 100) continue;

      matchingFiles.push({
        ...file,
        text: text.trim().substring(0, 3000)
      });

      console.log(`🟢 Match confirmé : ${file.name}`);
    } catch (err) {
      console.warn(`⚠️ Skip ${file.name} (erreur) : ${err.message}`);
    }
  }

  if (matchingFiles.length === 0) {
    console.warn("❌ Aucun fichier correspondant trouvé.");
  } else {
    console.log(`✅ ${matchingFiles.length} fichier(s) finalisé(s)`);
  }

  return matchingFiles;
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

  console.log(`✅ Fichier ${fileName} uploadé avec succès dans ${folderPath}`);
  return res.data.webUrl;
}

module.exports = {
  getAccessToken,
  searchFiles,
  listAllFilesInFolder,
  downloadFile,
  uploadDocxToSharePoint
};