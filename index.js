// index.js
require('dotenv').config();

const express = require('express');
const cors = require('cors');
const morgan = require('morgan');
const fs = require('fs');
const path = require('path');

const {
  getAccessToken,
  searchFiles,
  searchFilesLite,
  uploadDocxToSharePoint,
} = require('./sharepoint');

const { generateDocxWithImages } = require('./writeDocxWithImages');

// ───────────────────────────────────────────────────────────────────────────────
// Config serveur
// ───────────────────────────────────────────────────────────────────────────────
const app = express();

const PORT = process.env.PORT || 3000;
const BASE_PUBLIC_URL = (process.env.BASE_PUBLIC_URL || '').replace(/\/+$/, ''); // ex: https://4226-xxx.ngrok-free.app

app.use(cors());
app.use(express.json({ limit: '25mb' }));
app.use(morgan('dev'));

// Dossiers utiles
const tempDir = path.join(__dirname, 'temp');
const uploadDir = path.join(__dirname, 'uploads');

if (!fs.existsSync(tempDir)) fs.mkdirSync(tempDir);
if (!fs.existsSync(uploadDir)) fs.mkdirSync(uploadDir);

// Expose /uploads en statique
app.use('/uploads', express.static(uploadDir, {
  setHeaders: (res) => {
    res.set('Cache-Control', 'public, max-age=31536000, immutable');
  }
}));

// ───────────────────────────────────────────────────────────────────────────────
// Utilitaires
// ───────────────────────────────────────────────────────────────────────────────
const IMG_MD_RE = /!\[[^\]]*?\]\((.*?)\)/g;

function findMarkdownImageRefs(markdown = '') {
  const refs = [];
  let m;
  while ((m = IMG_MD_RE.exec(markdown)) !== null) {
    // m[1] = URL ou nom logique
    refs.push((m[1] || '').trim());
  }
  return refs;
}

function isBadImageRef(ref = '') {
  if (!ref) return true;
  // Interdire (on préfère échouer clairement plutôt que publier vide) :
  // - URLs internes à ChatGPT
  // - placeholders “path_to_sharepoint”
  // - URLs data: invalides (on ne les accepte pas dans le markdown, on attend /uploadImage)
  const lowered = ref.toLowerCase();
  if (lowered.includes('chat.openai.com')) return true;
  if (lowered.includes('path_to_sharepoint')) return true;
  if (lowered.startsWith('data:')) return true;
  return false;
}

function buildPublicUrlFor(filename) {
  if (!BASE_PUBLIC_URL) return null;
  return `${BASE_PUBLIC_URL}/uploads/${encodeURIComponent(filename)}`;
}

// ───────────────────────────────────────────────────────────────────────────────
// /health
// ───────────────────────────────────────────────────────────────────────────────
app.get('/health', (_req, res) => {
  res.json({
    ok: true,
    basePublicUrl: BASE_PUBLIC_URL || null,
    uploadsWritable: fs.existsSync(uploadDir),
    time: new Date().toISOString(),
  });
});

// ───────────────────────────────────────────────────────────────────────────────
// /uploadImage (JSON uniquement, pas de multipart)
// Body: { imageBase64: "data:image/png;base64,....", name: "capture-1.png" }
// ───────────────────────────────────────────────────────────────────────────────
app.post('/uploadImage', async (req, res) => {
  try {
    const { imageBase64, name } = req.body || {};

    if (!imageBase64 || !name) {
      return res.status(400).json({ error: 'Champ(s) manquant(s): imageBase64 et name requis.' });
    }

    // Accepte png/jpg/jpeg/webp
    const match = /^data:image\/(png|jpg|jpeg|webp);base64,([A-Za-z0-9+/=]+)$/.exec(imageBase64);
    if (!match) {
      return res.status(400).json({ error: 'Format imageBase64 invalide. Attendu: data:image/<png|jpg|jpeg|webp>;base64,...' });
    }

    const ext = match[1] === 'jpeg' ? 'jpg' : match[1];
    const safeName = name.replace(/[^\w.\-]/g, '_');
    const filename = safeName.endsWith(`.${ext}`) ? safeName : `${safeName}.${ext}`;
    const filePath = path.join(uploadDir, filename);

    const buffer = Buffer.from(match[2], 'base64');
    fs.writeFileSync(filePath, buffer);

    const publicUrl = buildPublicUrlFor(filename);
    if (!publicUrl) {
      return res.status(200).json({
        success: true,
        path: `/uploads/${filename}`,
        note: 'BASE_PUBLIC_URL non configuré. Le client doit préfixer manuellement.'
      });
    }

    return res.status(200).json({ success: true, url: publicUrl });
  } catch (err) {
    console.error('❌ ERREUR /uploadImage :', err);
    return res.status(500).json({ error: 'Erreur serveur lors de la sauvegarde de l’image.' });
  }
});

// ───────────────────────────────────────────────────────────────────────────────
// /ask — lecture intelligente depuis SharePoint
// ───────────────────────────────────────────────────────────────────────────────
app.post('/ask', async (req, res) => {
  try {
    const { question, keyword } = req.body || {};
    if (!question) {
      return res.status(400).json({ error: 'Le champ "question" est requis.' });
    }
    const keywords = Array.isArray(keyword) ? keyword : [keyword || question];

    const token = await getAccessToken();
    const files = await searchFiles(token, keywords);
    if (!files || files.length === 0) {
      return res.status(404).json({ error: 'Aucun fichier trouvé.' });
    }

    // Pour l’instant, on renvoie la liste brute (la génération “IA” peut être branchée ici si tu veux).
    return res.json({
      answer: 'Documents trouvés. (Cette route renvoie les fichiers; la synthèse peut être réalisée côté front ou via un appel IA séparé.)',
      files: files.map((f) => ({
        name: f.name,
        path: f.path,
        url: f.webUrl,
      })),
    });
  } catch (e) {
    console.error('❌ ERREUR /ask :', e);
    return res.status(500).json({ error: e.message || 'Erreur serveur /ask' });
  }
});

// ───────────────────────────────────────────────────────────────────────────────
// /write — création d’un DOCX depuis Markdown (+ images)
// Body: { procedureTitle, procedureContent, images?: [{name, data}] }
// ───────────────────────────────────────────────────────────────────────────────
app.post('/write', async (req, res) => {
  try {
    const { procedureTitle, procedureContent, images = [] } = req.body || {};
    if (!procedureTitle || !procedureContent) {
      return res.status(400).json({ error: 'Missing procedureTitle or procedureContent' });
    }

    // 1) Vérifier les références d’images dans le markdown
    const refs = findMarkdownImageRefs(procedureContent);

    // 1.a) Si le markdown contient des syntaxes d’images, on exige que chaque ref soit :
    //  - une URL de notre /uploads (BASE_PUBLIC_URL/... ou /uploads/...)
    //  - OU un “nom” correspondant à l’une des images fournies en base64 dans "images"
    if (refs.length > 0) {
      // construire l’index des images fournies
      const provided = new Set(images.map(i => (i.name || '').trim()));

      for (const ref of refs) {
        const r = ref.trim();
        const isUploadsUrl =
          r.startsWith('/uploads/') ||
          (BASE_PUBLIC_URL && r.startsWith(`${BASE_PUBLIC_URL}/uploads/`));

        const isProvidedName = provided.has(r);

        if (!isUploadsUrl && !isProvidedName) {
          // Vérifie aussi les cas manifestement mauvais
          if (isBadImageRef(r)) {
            return res.status(400).json({
              error: `Référence d’image invalide ou inaccessible: "${r}". 
- Utilise /uploadImage pour obtenir une URL ${BASE_PUBLIC_URL ? `(${BASE_PUBLIC_URL}/uploads/...)` : '(/uploads/...)'} 
- OU passe l’image dans le champ "images": [{ name, data }] et référence-la par son "name" dans le markdown.`,
            });
          }
          // Si c’est une URL http(s) “externe” non /uploads, on refuse aussi (pour éviter les 404 + procédures vides)
          if (/^https?:\/\//i.test(r)) {
            return res.status(400).json({
              error: `URL d’image externe non supportée: "${r}". Merci d’uploader l’image via /uploadImage puis d’utiliser l’URL renvoyée.`,
            });
          }
        }
      }
    }

    // 2) Générer le DOCX
    //    On passe les images base64 au générateur:
    //    Chaque image peut être référencée dans le markdown par son "name" (ex: ![X](capture-1.png))
    const buffer = await generateDocxWithImages(procedureContent, procedureTitle, images);
    if (!buffer) {
      return res.status(500).json({ error: 'Failed to generate DOCX' });
    }

    // 3) Upload vers SharePoint
    const token = await getAccessToken();
    const fileUrl = await uploadDocxToSharePoint(token, `${procedureTitle}.docx`, buffer);

    return res.json({
      message: `✅ Procédure "${procedureTitle}" enregistrée.`,
      fileUrl,
    });
  } catch (e) {
    console.error('❌ ERREUR /write :', e);
    return res.status(500).json({ error: e.message || 'Erreur serveur /write' });
  }
});

// ───────────────────────────────────────────────────────────────────────────────
// /list — recherche rapide
// Body: { keyword }
// ───────────────────────────────────────────────────────────────────────────────
app.post('/list', async (req, res) => {
  try {
    const { keyword } = req.body || {};
    if (!keyword) return res.status(400).json({ error: 'Mot-clé requis.' });

    const token = await getAccessToken();
    const files = await searchFilesLite(token, [keyword]);

    if (!files || files.length === 0) {
      return res.status(404).json({ error: 'Aucun fichier trouvé.' });
    }

    const list = files.map((f) => `• ${f.name}`).join('\n');
    const message = `📂 ${files.length} fichier(s) pour "${keyword}" :\n\n${list}`;

    return res.json({ count: files.length, files, message });
  } catch (e) {
    console.error('❌ ERREUR /list :', e);
    return res.status(500).json({ error: e.message || 'Erreur serveur /list' });
  }
});

// ───────────────────────────────────────────────────────────────────────────────
// Lancement serveur
// ───────────────────────────────────────────────────────────────────────────────
if (require.main === module) {
  app.listen(PORT, () => {
    console.log(`✅ Agent GPT SharePoint prêt sur http://localhost:${PORT}`);
    if (!BASE_PUBLIC_URL) {
      console.warn('⚠️  BASE_PUBLIC_URL non défini. Les URLs publiques des images ne seront pas construites.');
    }
  });
}

// Export pour tests (supertest)
module.exports = app;
