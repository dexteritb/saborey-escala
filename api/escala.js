// API serverless da Vercel para guardar a escala num único documento
// compartilhado (chave fixa "escala:current" no KV). Usada pelo
// remanejar/index.html quando a página está publicada na Vercel — se as
// variáveis do KV não estiverem configuradas no projeto, cada chamada
// responde com erro e a página cai de volta no localStorage sozinha.
const { kv } = require('@vercel/kv');

const KEY = 'escala:current';

module.exports = async function handler(req, res) {
  if (req.method === 'GET') {
    try {
      const data = await kv.get(KEY);
      res.status(200).json(data || null);
    } catch (e) {
      res.status(500).json({ error: 'kv indisponível' });
    }
    return;
  }

  if (req.method === 'POST') {
    let body = req.body;
    if (typeof body === 'string') {
      try { body = JSON.parse(body); } catch (e) { body = null; }
    }
    if (!body || typeof body !== 'object' || !Array.isArray(body.days)) {
      res.status(400).json({ error: 'corpo inválido' });
      return;
    }
    try {
      await kv.set(KEY, body);
      res.status(200).json({ ok: true });
    } catch (e) {
      res.status(500).json({ error: 'kv indisponível' });
    }
    return;
  }

  res.setHeader('Allow', 'GET, POST');
  res.status(405).json({ error: 'método não permitido' });
};
