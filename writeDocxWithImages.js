// writeDocxWithImages.js
// Génère un DOCX à partir de Markdown + images (base64 ou URLs /uploads)
// - Supporte titres, paragraphes, listes, blocs de code, images inline/isolées
// - Évite les erreurs "options.sections is not iterable" en garantissant toujours un tableau children[]

const fs = require('fs');
const path = require('path');
const axios = require('axios');
const { Document, Packer, Paragraph, TextRun, HeadingLevel, ImageRun } = require('docx');
const { marked } = require('marked');

// Dossier temp (utile si un jour on veut écrire des fichiers intermédiaires)
const tempDir = path.join(__dirname, 'temp');
if (!fs.existsSync(tempDir)) fs.mkdirSync(tempDir);

// ───────────────────────────────────────────────────────────────────────────────
// Utilitaires
// ───────────────────────────────────────────────────────────────────────────────

/** Retourne toutes les refs d'images trouvées dans le markdown (syntaxe ![alt](ref)) */
function extractMarkdownImageRefs(markdown = '') {
  const re = /!\[[^\]]*?\]\((.*?)\)/g;
  const refs = [];
  let m;
  while ((m = re.exec(markdown)) !== null) {
    if (m[1]) refs.push(m[1].trim());
  }
  return refs;
}

/** Télécharge une image via HTTP(S) et retourne un Buffer, sinon null */
async function fetchImage(url) {
  try {
    // On refuse les URLs internes ChatGPT (elles ne sont pas accessibles publié)
    if (url.toLowerCase().includes('chat.openai.com')) {
      console.warn(`⚠️  Image ignorée (URL ChatGPT non accessible): ${url}`);
      return null;
    }
    const resp = await axios.get(url, { responseType: 'arraybuffer', timeout: 15000 });
    return Buffer.from(resp.data);
  } catch (err) {
    console.error(`❌ Échec téléchargement image: ${url} — ${err.message}`);
    return null;
  }
}

/** Convertit "data:image/...;base64,..." vers Buffer, sinon null */
function dataUrlToBuffer(dataUrl) {
  const m = /^data:image\/(png|jpg|jpeg|webp);base64,([A-Za-z0-9+/=]+)$/i.exec(dataUrl || '');
  if (!m) return null;
  try {
    return Buffer.from(m[2], 'base64');
  } catch {
    return null;
  }
}

/** Normalise un texte (évite null/undefined) */
function text(t) {
  return (t || '').toString();
}

// ───────────────────────────────────────────────────────────────────────────────
// Parsing Markdown → Tokens (marked)
// ───────────────────────────────────────────────────────────────────────────────

/**
 * Décompose un paragraphe "inline" (bold, italique, image inline, code inline…)
 * pour générer des TextRun/ImageRun corrects.
 * - On ne va pas gérer tous les cas Markdown exotiques, mais les cas courants.
 */
async function inlineTokensToRuns(inlineTokens = [], imageMap = {}) {
  const runs = [];

  for (const tok of inlineTokens) {
    switch (tok.type) {
      case 'strong': // **bold**
        runs.push(new TextRun({ text: text(tok.text), bold: true }));
        break;

      case 'em': // *italic*
        runs.push(new TextRun({ text: text(tok.text), italics: true }));
        break;

      case 'codespan': // `code`
        runs.push(new TextRun({ text: text(tok.text), font: 'Courier New' }));
        break;

      case 'image': {
        // tok.text = alt, tok.href = ref
        const ref = text(tok.href);
        const buf = imageMap[ref];
        if (buf) {
          runs.push(
            new ImageRun({
              data: buf,
              transformation: { width: 640, height: 360 },
            })
          );
        } else {
          // image introuvable → on laisse l'alt en texte pour ne pas "perdre" l'info
          runs.push(new TextRun({ text: `[image: ${text(tok.text)}]` }));
        }
        break;
      }

      case 'link':
        // On met le texte + URL entre <> à défaut d'un vrai hyperlien docx (non essentiel)
        runs.push(new TextRun({ text: `${text(tok.text)} <${text(tok.href)}>` }));
        break;

      case 'text':
      default:
        runs.push(new TextRun({ text: text(tok.raw || tok.text) }));
        break;
    }
  }

  // Si rien n'a été généré, garder un petit espace pour éviter des paragraphes vides cassant le layout
  if (runs.length === 0) runs.push(new TextRun({ text: '' }));
  return runs;
}

/** Transforme les tokens "block" de marked → Paragraph[] (et ImageRun dans Paragraph) */
async function tokensToDocxParagraphs(tokens = [], imageMap = {}) {
  const paragraphs = [];

  for (const token of tokens) {
    switch (token.type) {
      case 'heading': {
        const lvl = Math.max(1, Math.min(3, token.depth || 1));
        paragraphs.push(
          new Paragraph({
            text: text(token.text),
            heading:
              lvl === 1
                ? HeadingLevel.HEADING_1
                : lvl === 2
                ? HeadingLevel.HEADING_2
                : HeadingLevel.HEADING_3,
            spacing: { before: 200, after: 120 },
          })
        );
        break;
      }

      case 'paragraph': {
        // paragraph.tokens = inline tokens (images inline, bold…)
        const runs = await inlineTokensToRuns(token.tokens || [{ type: 'text', text: token.text }], imageMap);
        paragraphs.push(new Paragraph({ children: runs, spacing: { after: 120 } }));
        break;
      }

      case 'text': {
        // texte brut (rare au niveau block), on le rend tel quel
        paragraphs.push(new Paragraph({ text: text(token.text), spacing: { after: 120 } }));
        break;
      }

      case 'code': {
        const lines = text(token.text).split('\n');
        for (const line of lines) {
          paragraphs.push(
            new Paragraph({
              children: [new TextRun({ text: line, font: 'Courier New' })],
              spacing: { after: 0 },
            })
          );
        }
        // espace après le bloc de code
        paragraphs.push(new Paragraph({ text: '', spacing: { after: 160 } }));
        break;
      }

      case 'list': {
        const isOrdered = !!token.ordered;
        let index = token.start || 1;

        for (const item of token.items || []) {
          // item.tokens -> inline du point de liste
          const runs = await inlineTokensToRuns(item.tokens || [{ type: 'text', text: item.text }], imageMap);

          if (isOrdered) {
            paragraphs.push(
              new Paragraph({
                children: [new TextRun({ text: `${index}. ` }), ...runs],
                spacing: { after: 80 },
              })
            );
            index++;
          } else {
            paragraphs.push(
              new Paragraph({
                text: '• ',
                children: runs,
                spacing: { after: 80 },
              })
            );
          }

          // sous-listes éventuelles
          if (item.tokens) {
            const subList = item.tokens.find((t) => t.type === 'list');
            if (subList) {
              const subParas = await tokensToDocxParagraphs([subList], imageMap);
              paragraphs.push(...subParas);
            }
          }
        }
        // petit espace après la liste
        paragraphs.push(new Paragraph({ text: '', spacing: { after: 120 } }));
        break;
      }

      case 'image': {
        // image "bloc" toute seule
        const ref = text(token.href);
        const buf = imageMap[ref];
        if (buf) {
          paragraphs.push(
            new Paragraph({
              children: [
                new ImageRun({
                  data: buf,
                  transformation: { width: 640, height: 360 },
                }),
              ],
              spacing: { after: 160 },
            })
          );
        } else {
          // Si pas d'image disponible, on met l'alt pour signaler le manquant
          paragraphs.push(new Paragraph({ text: `[image: ${text(token.text)}]`, spacing: { after: 120 } }));
        }
        break;
      }

      case 'blockquote': {
        // On rend la citation avec un léger préfixe
        const quoteText = (token.tokens || [])
          .map((t) => (t.text ? t.text : ''))
          .join('\n');
        paragraphs.push(
          new Paragraph({
            children: [new TextRun({ text: `> ${text(quoteText)}`, italics: true })],
            spacing: { after: 120 },
          })
        );
        break;
      }

      case 'hr': {
        // séparateur
        paragraphs.push(new Paragraph({ text: '—'.repeat(20), spacing: { before: 120, after: 120 } }));
        break;
      }

      default:
        // on ignore ce qu'on ne gère pas explicitement, mais on ne casse pas
        break;
    }
  }

  // Toujours retourner un tableau (docx attend children: Paragraph[])
  if (paragraphs.length === 0) {
    paragraphs.push(new Paragraph({ text: '' }));
  }
  return paragraphs;
}

// ───────────────────────────────────────────────────────────────────────────────
// Génération DOCX (fonction exportée)
// ───────────────────────────────────────────────────────────────────────────────

/**
 * @param {string} markdown             - Contenu Markdown
 * @param {string} title                - Titre (optionnel, non utilisé comme heading automatique)
 * @param {Array<{name: string, data: string}>} imagesBase64 - Images passées par /write (base64 data URL)
 * @returns {Promise<Buffer|null>} Buffer du .docx
 */
async function generateDocxWithImages(markdown, title = '', imagesBase64 = []) {
  try {
    const imageMap = {};

    // 1) Charger les images reçues en base64 (référencées par leur "name" dans le markdown)
    for (const img of imagesBase64) {
      if (!img || !img.name || !img.data) continue;
      const buf = dataUrlToBuffer(img.data);
      if (!buf) {
        console.warn(`⚠️  Image base64 invalide ignorée: ${img.name}`);
        continue;
      }
      imageMap[img.name.trim()] = buf;
    }

    // 2) Chercher d'éventuelles références d'images dans le markdown
    const refs = extractMarkdownImageRefs(markdown);

    // 3) Pour les refs qui sont des URLs http(s) (ex: BASE_PUBLIC_URL/uploads/xxx.png), on tente un download
    for (const ref of refs) {
      const r = (ref || '').trim();
      if (!r) continue;

      const isHttp = /^https?:\/\//i.test(r);
      const isAlreadyLoaded = !!imageMap[r];

      if (isHttp && !isAlreadyLoaded) {
        const buf = await fetchImage(r);
        if (buf) {
          imageMap[r] = buf;
        } else {
          console.warn(`⚠️  Image non résolue: ${r}`);
        }
      }
    }

    // 4) Parser le markdown avec marked (lexer)
    const tokens = marked.lexer(markdown || '', {
      gfm: true,
      breaks: true,
      smartLists: true,
    });

    // 5) Convertir en Paragraph[]
    const children = await tokensToDocxParagraphs(tokens, imageMap);

    // 6) Créer le document
    const doc = new Document({
      sections: [
        {
          properties: {},
          children, // toujours un array de Paragraph
        },
      ],
    });

    // 7) Export buffer
    const buffer = await Packer.toBuffer(doc);
    return buffer;
  } catch (err) {
    console.error('❌ Erreur dans generateDocxWithImages :', err);
    return null;
  }
}

module.exports = { generateDocxWithImages };
