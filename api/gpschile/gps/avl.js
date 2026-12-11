// POST /api/gpschile/gps/avl  { "data": [ { imei, plate, date (UTC-0), lat, lon, speed, … } ] }
// Valida el token y reenvía el lote al Apps Script del dashboard, que guarda las
// posiciones de Minera Los Pelambres en la pestaña "Recorrido MLP" del Unificador.
const { tokenValido, tokenDeRequest } = require('../_token');

module.exports = async (req, res) => {
  if (req.method !== 'POST') return res.status(405).send('Method Not Allowed');
  if (!tokenValido(tokenDeRequest(req))) return res.status(401).json({});

  let body = req.body;
  if (typeof body === 'string') { try { body = JSON.parse(body); } catch (e) { body = null; } }
  const data = body && Array.isArray(body.data) ? body.data : (Array.isArray(body) ? body : null);
  if (!data) return res.status(400).send("Value cannot be null. (Parameter 'request')");
  if (!data.length) return res.status(200).json({ data: [] });

  try {
    const r = await fetch(process.env.GAS_INGEST_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ source: 'gps_avl', secret: process.env.GAS_INGEST_SECRET, data: data }),
      redirect: 'follow'
    });
    const txt = await r.text();
    let out = null;
    try { out = JSON.parse(txt); } catch (e) { out = null; }
    if (!out || !out.ok) {
      console.error('Apps Script rechazó el lote', r.status, txt.slice(0, 300));
      return res.status(502).json({ error: 'No se pudo guardar el lote' });
    }
    console.log('Lote GPS', JSON.stringify(out));
    return res.status(200).json({ data: data });
  } catch (e) {
    console.error('Error reenviando a Apps Script', e && e.message);
    return res.status(502).json({ error: 'No se pudo guardar el lote' });
  }
};
