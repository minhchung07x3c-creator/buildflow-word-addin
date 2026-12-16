/* Máy chủ trung gian đăng nhập bền lâu cho app Ảnh thi công.
   Chạy trên Cloudflare Worker (miễn phí). Xem README.md cùng thư mục.

   Luồng:
   1) App chuyển tới /auth/start?device=<id>&secret_hash=<sha256 của bí mật máy>
   2) Worker chuyển sang Google (authorization code, offline, consent)
   3) Google quay lại /auth/callback, Worker đổi code lấy refresh token,
      lưu vào KV (binding TOKENS) khóa device:<id>, rồi chuyển về app.
   4) App cần vé mới: POST /token {deviceId, secret} -> Worker kiểm tra
      sha256(secret) khớp bản đã lưu thì xin access token mới từ Google.
   5) POST /logout {deviceId, secret} xóa bản ghi.

   Secrets đặt trong Cloudflare (KHÔNG ghi vào file này):
   GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET, APP_ORIGIN,
   STATE_SECRET (không bắt buộc; thiếu thì dùng GOOGLE_CLIENT_SECRET ký state). */

const DRIVE_SCOPE = 'https://www.googleapis.com/auth/drive.file';
const OAUTH_SCOPE = 'openid email ' + DRIVE_SCOPE;

// __PURE_START__
// Hàm thuần (harness kiểm tra bằng node, không gọi mạng).
function b64urlEncode(bytes) {
  let bin = '';
  bytes.forEach(b => { bin += String.fromCharCode(b); });
  return btoa(bin).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}
function b64urlDecode(text) {
  const s = text.replace(/-/g, '+').replace(/_/g, '/');
  const bin = atob(s + '='.repeat((4 - s.length % 4) % 4));
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}
async function sha256Hex(text) {
  const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text));
  return [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, '0')).join('');
}
async function hmacHex(keyText, dataText) {
  const key = await crypto.subtle.importKey(
    'raw', new TextEncoder().encode(keyText),
    { name: 'HMAC', hash: 'SHA-256' }, false, ['sign']);
  const sig = await crypto.subtle.sign('HMAC', key, new TextEncoder().encode(dataText));
  return [...new Uint8Array(sig)].map(b => b.toString(16).padStart(2, '0')).join('');
}
function safeEqual(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string' || a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}
async function signState(payload, secret) {
  const body = b64urlEncode(new TextEncoder().encode(JSON.stringify(payload)));
  return body + '.' + await hmacHex(secret, body);
}
async function verifyState(state, secret) {
  if (!state || typeof state !== 'string') return null;
  const dot = state.lastIndexOf('.');
  if (dot < 1) return null;
  const body = state.slice(0, dot);
  const sig = state.slice(dot + 1);
  if (!safeEqual(sig, await hmacHex(secret, body))) return null;
  try {
    const payload = JSON.parse(new TextDecoder().decode(b64urlDecode(body)));
    if (!payload.d || !payload.h || !payload.exp || payload.exp < Date.now()) return null;
    return payload;
  } catch (_) { return null; }
}
function validDeviceId(id) { return /^[A-Za-z0-9-]{8,80}$/.test(id || ''); }
function validSecretHash(h) { return /^[0-9a-f]{64}$/.test(h || ''); }
// __PURE_END__

function stateSecret(env) { return env.STATE_SECRET || env.GOOGLE_CLIENT_SECRET || ''; }
function appOrigin(env) {
  try { return new URL(env.APP_ORIGIN).origin; } catch (_) { return ''; }
}
function corsHeaders(env, request) {
  const allowed = appOrigin(env);
  const origin = request.headers.get('Origin') || '';
  const headers = {
    'Access-Control-Allow-Methods': 'POST, OPTIONS',
    'Access-Control-Allow-Headers': 'Content-Type',
    'Access-Control-Max-Age': '86400',
    'Vary': 'Origin'
  };
  if (allowed && origin === allowed) headers['Access-Control-Allow-Origin'] = allowed;
  return headers;
}
function json(env, request, data, status = 200) {
  return new Response(JSON.stringify(data), {
    status,
    headers: Object.assign({ 'Content-Type': 'application/json; charset=utf-8' },
      corsHeaders(env, request))
  });
}
function redirectToApp(env, params) {
  const base = String(env.APP_ORIGIN || '').replace(/#.*$/, '');
  const hash = new URLSearchParams(params).toString();
  return Response.redirect(base + '#' + hash, 302);
}
async function googleToken(env, form) {
  const res = await fetch('https://oauth2.googleapis.com/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams(Object.assign({
      client_id: env.GOOGLE_CLIENT_ID,
      client_secret: env.GOOGLE_CLIENT_SECRET
    }, form)).toString()
  });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(data.error_description || data.error || ('HTTP ' + res.status));
  return data;
}
async function readDevice(env, deviceId) {
  const raw = await env.TOKENS.get('device:' + deviceId);
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (_) { return null; }
}
async function checkSecret(env, body) {
  if (!body || !validDeviceId(body.deviceId) || typeof body.secret !== 'string' || !body.secret) {
    return null;
  }
  const rec = await readDevice(env, body.deviceId);
  if (!rec || !rec.refreshToken || !rec.secretHash) return null;
  const hash = await sha256Hex(body.secret);
  return safeEqual(hash, rec.secretHash) ? rec : null;
}

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    const path = url.pathname.replace(/\/+$/, '') || '/';

    if (request.method === 'OPTIONS') {
      return new Response(null, { status: 204, headers: corsHeaders(env, request) });
    }
    if (!env.GOOGLE_CLIENT_ID || !env.GOOGLE_CLIENT_SECRET || !env.APP_ORIGIN || !env.TOKENS) {
      return json(env, request, { error: 'Worker chưa cấu hình đủ secrets/KV. Xem server/README.md.' }, 500);
    }

    // --- Bắt đầu đăng nhập: app gửi device id + hash của bí mật máy ---
    if (path === '/auth/start' && request.method === 'GET') {
      const device = url.searchParams.get('device') || '';
      const secretHash = url.searchParams.get('secret_hash') || '';
      if (!validDeviceId(device) || !validSecretHash(secretHash)) {
        return redirectToApp(env, { auth: 'error', message: 'Thiếu mã máy đăng nhập.' });
      }
      const nonceBytes = new Uint8Array(16);
      crypto.getRandomValues(nonceBytes);
      const state = await signState({
        d: device, h: secretHash,
        n: b64urlEncode(nonceBytes),
        exp: Date.now() + 10 * 60 * 1000
      }, stateSecret(env));
      const authUrl = 'https://accounts.google.com/o/oauth2/v2/auth?' + new URLSearchParams({
        client_id: env.GOOGLE_CLIENT_ID,
        redirect_uri: url.origin + '/auth/callback',
        response_type: 'code',
        scope: OAUTH_SCOPE,
        access_type: 'offline',
        prompt: 'consent',
        include_granted_scopes: 'true',
        state
      }).toString();
      return Response.redirect(authUrl, 302);
    }

    // --- Google quay lại kèm code ---
    if (path === '/auth/callback' && request.method === 'GET') {
      const code = url.searchParams.get('code') || '';
      const payload = await verifyState(url.searchParams.get('state') || '', stateSecret(env));
      if (!code || !payload) {
        return redirectToApp(env, { auth: 'error', message: 'Đăng nhập hết hạn hoặc không hợp lệ, hãy thử lại.' });
      }
      try {
        const tokens = await googleToken(env, {
          code,
          grant_type: 'authorization_code',
          redirect_uri: url.origin + '/auth/callback'
        });
        if (!tokens.refresh_token) {
          return redirectToApp(env, { auth: 'error', message: 'Google không cấp chìa khóa dài hạn, hãy đăng nhập lại.' });
        }
        let email = '';
        try {
          const info = await fetch('https://www.googleapis.com/oauth2/v3/userinfo', {
            headers: { Authorization: 'Bearer ' + tokens.access_token }
          });
          if (info.ok) email = (await info.json()).email || '';
        } catch (_) {}
        await env.TOKENS.put('device:' + payload.d, JSON.stringify({
          refreshToken: tokens.refresh_token,
          email,
          secretHash: payload.h,
          updatedAt: Date.now()
        }));
        return redirectToApp(env, { auth: 'ok', email });
      } catch (e) {
        return redirectToApp(env, { auth: 'error', message: 'Đổi mã đăng nhập thất bại: ' + e.message });
      }
    }

    // --- App xin vé mới bằng bí mật máy ---
    if (path === '/token' && request.method === 'POST') {
      let body = null;
      try { body = await request.json(); } catch (_) {}
      const rec = await checkSecret(env, body);
      if (!rec) return json(env, request, { error: 'Chưa đăng nhập bền lâu trên máy này.' }, 401);
      try {
        const tokens = await googleToken(env, {
          grant_type: 'refresh_token',
          refresh_token: rec.refreshToken
        });
        return json(env, request, {
          access_token: tokens.access_token,
          expires_in: tokens.expires_in || 3599,
          email: rec.email || ''
        });
      } catch (e) {
        return json(env, request, { error: 'Google từ chối gia hạn: ' + e.message }, 401);
      }
    }

    // --- Đăng xuất: xóa chìa khóa dài hạn của máy ---
    if (path === '/logout' && request.method === 'POST') {
      let body = null;
      try { body = await request.json(); } catch (_) {}
      const rec = await checkSecret(env, body);
      if (!rec) return json(env, request, { error: 'Không tìm thấy phiên đăng nhập của máy này.' }, 401);
      await env.TOKENS.delete('device:' + body.deviceId);
      return json(env, request, { ok: true });
    }

    if (path === '/' && request.method === 'GET') {
      return new Response('Ảnh thi công auth worker: đang chạy.', {
        headers: { 'Content-Type': 'text/plain; charset=utf-8' }
      });
    }
    return json(env, request, { error: 'Không tìm thấy đường dẫn.' }, 404);
  }
};
