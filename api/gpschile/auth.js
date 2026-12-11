// POST /api/gpschile/auth  { "email": "...", "password": "..." }  →  200 <TOKEN> | 401
const { crearToken, igualSeguro } = require('./_token');

module.exports = (req, res) => {
  if (req.method !== 'POST') return res.status(405).send('Method Not Allowed');
  let body = req.body || {};
  if (typeof body === 'string') { try { body = JSON.parse(body); } catch (e) { body = {}; } }
  const ok = igualSeguro((body.email || '').trim().toLowerCase(), (process.env.GPS_INGEST_EMAIL || '').trim().toLowerCase()) &&
    igualSeguro(body.password, process.env.GPS_INGEST_PASSWORD);
  if (!ok || !process.env.GPS_TOKEN_SECRET) return res.status(401).send('Invalid email or password');
  res.setHeader('Content-Type', 'text/plain; charset=utf-8');
  return res.status(200).send(crearToken(body.email));
};
