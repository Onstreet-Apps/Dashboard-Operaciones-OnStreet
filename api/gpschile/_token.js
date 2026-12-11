// Token firmado (HMAC) sin estado, válido 30 minutos, como indica la API de GPS Chile.
const crypto = require('crypto');

const DURACION_MS = 30 * 60 * 1000;

function b64url(buf) {
  return Buffer.from(buf).toString('base64').replace(/=+$/, '').replace(/\+/g, '-').replace(/\//g, '_');
}

function firmar(payload) {
  return b64url(crypto.createHmac('sha256', process.env.GPS_TOKEN_SECRET || '').update(payload).digest());
}

function crearToken(email) {
  const payload = b64url(JSON.stringify({ sub: email, exp: Date.now() + DURACION_MS }));
  return payload + '.' + firmar(payload);
}

function tokenValido(token) {
  if (!process.env.GPS_TOKEN_SECRET || !token) return false;
  const partes = String(token).split('.');
  if (partes.length !== 2) return false;
  const esperado = Buffer.from(firmar(partes[0]));
  const recibido = Buffer.from(partes[1]);
  if (esperado.length !== recibido.length || !crypto.timingSafeEqual(esperado, recibido)) return false;
  try {
    const datos = JSON.parse(Buffer.from(partes[0].replace(/-/g, '+').replace(/_/g, '/'), 'base64').toString());
    return typeof datos.exp === 'number' && datos.exp > Date.now();
  } catch (e) {
    return false;
  }
}

// La documentación usa "Authorization: Bearer <TOKEN>" y también "Authorization-Token: <TOKEN>".
function tokenDeRequest(req) {
  const h = req.headers || {};
  const a = String(h['authorization'] || '').trim();
  if (a) return a.replace(/^Bearer\s+/i, '').replace(/^"|"$/g, '');
  return String(h['authorization-token'] || '').trim().replace(/^"|"$/g, '');
}

function igualSeguro(a, b) {
  const x = Buffer.from(String(a || '')), y = Buffer.from(String(b || ''));
  return x.length === y.length && x.length > 0 && crypto.timingSafeEqual(x, y);
}

module.exports = { crearToken, tokenValido, tokenDeRequest, igualSeguro };
