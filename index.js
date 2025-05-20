require('dotenv').config();
const express = require('express');
const fs = require('fs');
const path = require('path');
const { execSync } = require('child_process');
const { v4: uuidv4 } = require('uuid');
const OpenAI = require('openai');
const {
  getAccessToken,
  searchFiles,
  searchFilesLite,
  uploadDocxToSharePoint
} = require('./sharepoint');
const { extractText } = require('./extractors');

const app = express();
app.use(express.json());

const openai = new OpenAI({ apiKey: process.env.OPENAI_API_KEY });

const tempDir = path.join(__dirname, 'temp');
if (!fs.existsSync(tempDir)) fs.mkdirSync(tempDir);

function createDocxWithLibreOffice(content, filename) {
  const id = uuidv4();
  const txtPath = path.join(tempDir, `${id}.txt`);
  const docxPath = path.join(tempDir, `${id}.docx`);

  fs.writeFileSync(txtPath, content, 'utf-8');

  try {
    execSync(`soffice --headless --convert-to docx "${txtPath}" --outdir "${tempDir}"`);
    const buffer = fs.readFileSync(docxPath);
    fs.unlinkSync(txtPath);
    fs.unlinkSync(docxPath);
    return buffer;
  } catch (err) {
    console.error("❌ Conversion LibreOffice échouée :", err.message);
    return null;
  }
}

// 🔍 Lecture intelligente
app.post('/ask', async (req, res) => {
  try {
    const { question, keyword } = req.body;
    const keywords = Array.isArray(keyword) ? keyword : [keyword || question];

    const token = await getAccessToken();
    const files = await searchFiles(token, keywords);
    if (files.length === 0) return res.status(404).json({ error: 'Aucun fichier trouvé.' });

    const links = files.map(f => `• [${f.name}](${f.webUrl})`).join('\n');
    const texts = files.map(f => `---\n🗂️ ${f.path}\n\n${f.text}`).join('\n\n');

    const prompt = `
Tu es InfraGPT, assistant IA connecté à la documentation technique stockée dans SharePoint.

Tu dois répondre uniquement à partir des documents suivants.

Si tu ne trouves pas la réponse dans ces textes, dis simplement :
"Je n'ai pas trouvé cette information dans les documents disponibles."
${links}

---

EXTRAITS :
${texts}

---

QUESTION :
${question}

---

Réponds clairement, en indiquant les documents utilisés.
`;

    const completion = await openai.chat.completions.create({
      model: "gpt-4",
      messages: [{ role: "user", content: prompt }]
    });

    res.json({ answer: completion.choices[0].message.content });

  } catch (e) {
    console.error("❌ ERREUR /ask :", e);
    res.status(500).json({ error: e.message });
  }
});

// ✍️ Écriture de procédure
app.post('/write', async (req, res) => {
  try {
    const { procedureTitle, procedureContent } = req.body;
    if (!procedureTitle || !procedureContent) {
      return res.status(400).json({ error: "Missing procedureTitle or procedureContent" });
    }

    const fileName = `${procedureTitle}.docx`.replace(/[/\\?%*:|"<>]/g, '-');
    const buffer = createDocxWithLibreOffice(procedureContent, fileName);
    if (!buffer) return res.status(500).json({ error: "Failed to generate DOCX" });

    const token = await getAccessToken();
    const fileUrl = await uploadDocxToSharePoint(token, fileName, buffer);

    res.json({
      message: `✅ Procédure "${procedureTitle}" enregistrée.`,
      fileUrl
    });

  } catch (e) {
    console.error("❌ ERREUR /write :", e);
    res.status(500).json({ error: e.message });
  }
});

// 📂 Listing rapide de fichiers
app.post('/list', async (req, res) => {
  try {
    const { keyword } = req.body;
    if (!keyword) return res.status(400).json({ error: "Mot-clé requis." });

    const token = await getAccessToken();
    const files = await searchFilesLite(token, [keyword]);

    if (files.length === 0) {
      return res.status(404).json({ error: "Aucun fichier trouvé." });
    }

    const list = files.map(f => `• [${f.name}](${f.webUrl})`).join('\n');
    const message = `📂 ${files.length} fichier(s) trouvé(s) pour "${keyword}" :\n\n${list}`;

    res.json({ count: files.length, files, message });
  } catch (e) {
    console.error("❌ ERREUR /list :", e);
    res.status(500).json({ error: e.message });
  }
});

// ✅ EXPORT pour les tests avec Supertest
module.exports = app;

// 🚀 Si lancé directement, démarre le serveur (prod/dev)
if (require.main === module) {
  app.listen(3000, () => {
    console.log('✅ Agent GPT SharePoint prêt sur http://localhost:3000');
  });
}