const fs = require('fs');
const path = require('path');
const { execSync } = require('child_process');
const pdfParse = require('pdf-parse');
const mammoth = require('mammoth');
const { v4: uuidv4 } = require('uuid');

const tempDir = path.join(__dirname, '../temp');
if (!fs.existsSync(tempDir)) fs.mkdirSync(tempDir);

function isLibreOfficeAvailable() {
  try {
    execSync('soffice --version', { stdio: 'ignore' });
    return true;
  } catch {
    console.warn('⚠️ LibreOffice (soffice) non trouvé dans le PATH.');
    return false;
  }
}

function convertFile(inputBuffer, originalName, targetExt = 'docx') {
  const id = uuidv4();
  const inputPath = path.join(tempDir, `${id}-${originalName}`);
  const outputDir = tempDir;

  fs.writeFileSync(inputPath, inputBuffer);

  try {
    execSync(`soffice --headless --convert-to ${targetExt} "${inputPath}" --outdir "${outputDir}"`);
    const baseName = path.basename(originalName, path.extname(originalName));
    const converted = path.join(outputDir, `${baseName}.${targetExt}`);
    const renamed = path.join(outputDir, `${id}-${baseName}.${targetExt}`);

    if (fs.existsSync(converted)) {
      fs.renameSync(converted, renamed);
    }

    return renamed;
  } catch (err) {
    console.error(`❌ Conversion échouée pour ${originalName} :`, err.message);
    return null;
  } finally {
    fs.unlinkSync(inputPath);
  }
}

async function extractText(filename, buffer) {
  const ext = path.extname(filename).toLowerCase();

  try {
    if (ext === '.pdf') {
      const data = await pdfParse(buffer);
      return data.text;
    }

    if (ext === '.docx') {
      const { value } = await mammoth.extractRawText({ buffer });
      return value;
    }

    if (ext === '.txt') {
      return buffer.toString('utf-8');
    }

    if (['.doc', '.rtf', '.odt'].includes(ext)) {
      if (!isLibreOfficeAvailable()) throw new Error('LibreOffice non installé');

      const convertedPath = convertFile(buffer, filename, 'docx');
      if (convertedPath && fs.existsSync(convertedPath)) {
        const fileBuffer = fs.readFileSync(convertedPath);
        const { value } = await mammoth.extractRawText({ buffer: fileBuffer });
        fs.unlinkSync(convertedPath);
        return value;
      }
    }

    return buffer.toString('utf-8');
  } catch (err) {
    console.error(`❌ Extraction impossible pour ${filename} :`, err.message);
    return null;
  }
}

module.exports = { extractText };
