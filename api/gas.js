// Vercel serverless function: /api/gas
// Set GAS_WEB_APP_URL in Vercel Project Settings -> Environment Variables.
export default async function handler(req, res) {
  if (req.method !== 'POST') {
    res.setHeader('Allow', 'POST');
    return res.status(405).json({ ok: false, error: 'METHOD_NOT_ALLOWED' });
  }

  const gasUrl = process.env.GAS_WEB_APP_URL;
  if (!gasUrl) {
    return res.status(500).json({ ok: false, error: 'GAS_WEB_APP_URL_NOT_CONFIGURED' });
  }

  try {
    const payload = typeof req.body === 'string' ? JSON.parse(req.body) : req.body;
    if (!payload || typeof payload.fn !== 'string' || !Array.isArray(payload.args)) {
      return res.status(400).json({ ok: false, error: 'INVALID_REQUEST' });
    }

    // Server-to-server request; the browser only talks to this same-origin route.
    const gasResponse = await fetch(gasUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
      redirect: 'follow'
    });

    const responseText = await gasResponse.text();
    let data;
    try {
      data = JSON.parse(responseText);
    } catch (_) {
      return res.status(502).json({
        ok: false,
        error: 'INVALID_APPS_SCRIPT_RESPONSE',
        detail: responseText.slice(0, 300)
      });
    }

    return res.status(gasResponse.ok ? 200 : 502).json(data);
  } catch (error) {
    return res.status(502).json({
      ok: false,
      error: 'APPS_SCRIPT_CONNECTION_FAILED',
      detail: String(error && error.message || error)
    });
  }
}
