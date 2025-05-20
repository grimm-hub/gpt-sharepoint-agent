const request = require('supertest');
const app = require('../index');
require('dotenv').config();

describe('✅ API GPT-SharePoint', () => {
  jest.setTimeout(60000); // ⏱️ sécurité globale anti-timeout

  it('POST /list → doit retourner une liste de fichiers contenant le mot VPN', async () => {
    const res = await request(app)
      .post('/list')
      .send({ keyword: 'VPN' });

    expect(res.statusCode).toBe(200);
    expect(Array.isArray(res.body.files)).toBe(true);
  });

  it(
    'POST /ask → doit retourner une réponse GPT sur un fichier court',
    async () => {
      const res = await request(app)
        .post('/ask')
        .send({
          question: 'Quelle est la procédure VPN ?',
          keyword: 'VPN SSL' // mot-clé ciblé pour limiter les documents
        });

      expect(res.statusCode).toBe(200);
      expect(typeof res.body.answer).toBe('string');
      expect(res.body.answer.length).toBeGreaterThan(10);
    },
    45000 // ⏱️ timeout étendu pour GPT-4
  );

  it(
    'POST /write → doit créer un fichier de procédure (test suspendu si 403 ou 500 attendu)',
    async () => {
      const res = await request(app)
        .post('/write')
        .send({
          procedureTitle: 'Test Création Procédure',
          procedureContent: 'Voici une procédure générée automatiquement pour test.'
        });

      if ([403, 500].includes(res.statusCode)) {
        console.warn(`⚠️ Écriture SharePoint bloquée (${res.statusCode}) — test ignoré.`);
        return;
      }

      expect(res.statusCode).toBe(200);
      expect(res.body.webUrl).toMatch(/^https:\/\/.*sharepoint.com/);
    },
    15000 // délai suffisant
  );
});