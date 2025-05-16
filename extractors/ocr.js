const Tesseract = require('tesseract.js');
const sharp = require('sharp');

/**
 * Effectue un OCR sur une image Buffer
 */
async function extractTextFromImage(buffer) {
  try {
    const imgBuffer = await sharp(buffer).png().toBuffer();
    const result = await Tesseract.recognize(imgBuffer, 'fra'); // ou 'eng' si besoin
    return result.data.text;
  } catch (e) {
    console.error("❌ Erreur OCR :", e.message);
    return "";
  }
}

module.exports = { extractTextFromImage };
