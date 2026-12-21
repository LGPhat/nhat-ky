const webpush = require('web-push');

const DEFAULT_GAS_API_URL =
  'https://script.google.com/macros/s/AKfycbyn3nBkbuckTtPbbgDGYJvMeQVw937zBh2OzldYXIK6mT5Wcm4m3XlZPKES5VDr-kGrMw/exec';

function setCors(res) {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  res.setHeader('Cache-Control', 'no-store');
}

async function callGas(payload) {
  const gasUrl = process.env.GAS_API_URL || DEFAULT_GAS_API_URL;
  const response = await fetch(gasUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify(payload),
    redirect: 'follow'
  });
  if (!response.ok) {
    throw new Error('GAS HTTP ' + response.status);
  }
  return await response.json();
}

module.exports = async function handler(req, res) {
  setCors(res);

  if (req.method === 'OPTIONS') {
    return res.status(200).end();
  }

  const vapidPublic = (process.env.VAPID_PUBLIC_KEY || '').trim();
  const vapidPrivate = (process.env.VAPID_PRIVATE_KEY || '').trim();
  const vapidSubject = (process.env.VAPID_SUBJECT || 'mailto:giaphatle2103@gmail.com').trim();
  const configured = Boolean(vapidPublic && vapidPrivate);

  if (req.method === 'GET') {
    return res.status(200).json({
      ok: true,
      configured: configured,
      publicKey: vapidPublic
    });
  }

  if (req.method !== 'POST') {
    return res.status(405).json({ ok: false, error: 'Method not allowed' });
  }

  if (!configured) {
    return res.status(200).json({
      ok: false,
      configured: false,
      error: 'Chưa cấu hình VAPID_PUBLIC_KEY và VAPID_PRIVATE_KEY trên Vercel.'
    });
  }

  let body = req.body;
  if (typeof body === 'string') {
    try {
      body = JSON.parse(body);
    } catch (e) {
      return res.status(400).json({ ok: false, error: 'Invalid JSON body' });
    }
  }
  body = body || {};

  const pin = String(body.pin || '').trim();
  if (!pin) {
    return res.status(401).json({ ok: false, error: 'Thiếu mã PIN xác thực' });
  }

  try {
    webpush.setVapidDetails(vapidSubject, vapidPublic, vapidPrivate);

    const subsRes = await callGas({ action: 'getPushSubs', pin: pin });
    if (!subsRes || !subsRes.ok) {
      return res.status(403).json({
        ok: false,
        error: (subsRes && subsRes.error) || 'Không xác thực được với Apps Script'
      });
    }

    const allSubs = Array.isArray(subsRes.subscriptions) ? subsRes.subscriptions : [];
    const excludeEndpoint = String(body.excludeEndpoint || '').trim();
    const senderDeviceId = String(body.senderDeviceId || '').trim();
    const testSelf = Boolean(body.testSelf);

    const targets = allSubs.filter((sub) => {
      if (!sub || !sub.endpoint || !sub.keys || !sub.keys.p256dh || !sub.keys.auth) {
        return false;
      }
      const isSelf =
        (excludeEndpoint && sub.endpoint === excludeEndpoint) ||
        (senderDeviceId && sub.device_id === senderDeviceId);
      return testSelf ? isSelf : !isSelf;
    });

    const payloadJson = JSON.stringify({
      title: String(body.title || 'Nhật Ký Tình Yêu ♥'),
      body: String(body.body || 'Có cập nhật mới từ người thương ♥'),
      icon: './icon-192.png',
      badge: './icon-192.png',
      tag: String(body.tag || 'nhat-ky-' + Date.now()),
      silent: false,
      vibrate: [180, 90, 220],
      data: Object.assign({ tab: 'home', playChime: true }, body.data || {})
    });

    let sent = 0;
    let failed = 0;
    const expiredEndpoints = [];

    await Promise.all(
      targets.map(async (sub) => {
        try {
          await webpush.sendNotification(
            { endpoint: sub.endpoint, keys: sub.keys },
            payloadJson,
            { TTL: 86400, urgency: 'high' }
          );
          sent += 1;
        } catch (err) {
          failed += 1;
          const code = err && err.statusCode;
          if (code === 404 || code === 410) {
            expiredEndpoints.push(sub.endpoint);
          }
        }
      })
    );

    // Dọn các subscription đã hết hạn khỏi Google Sheets
    for (const ep of expiredEndpoints) {
      try {
        await callGas({ action: 'deletePushSub', pin: pin, endpoint: ep });
      } catch (e) {}
    }

    return res.status(200).json({
      ok: true,
      configured: true,
      totalRegistered: allSubs.length,
      totalTargets: targets.length,
      sent: sent,
      failed: failed
    });
  } catch (err) {
    return res.status(500).json({
      ok: false,
      error: err && err.message ? err.message : 'Push server error'
    });
  }
};
