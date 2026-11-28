import { createHash, createHmac, randomBytes, timingSafeEqual } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { createServer } from 'node:http';
import { isIP } from 'node:net';

const { ACCESS_PASSWORD, SESSION_SECRET, RENDER, PORT = '10000', HOST = '0.0.0.0' } = process.env;
if (!ACCESS_PASSWORD?.trim() || !SESSION_SECRET?.trim()) {
  throw new Error('Configure ACCESS_PASSWORD and SESSION_SECRET before starting the service.');
}

const sessionSeconds = 12 * 60 * 60;
const windowMs = 5 * 60 * 1000;
const attempts = new Map();
const cookieName = '__Host-sales_invoice_session';
const passwordHash = value => createHash('sha256').update(value).digest();
const expectedPassword = passwordHash(ACCESS_PASSWORD);
const sessionKey = createHmac('sha256', SESSION_SECRET).update(expectedPassword).digest();
const signature = value => createHmac('sha256', sessionKey).update(value).digest();

function sessionCookie() {
  const expires = Math.floor(Date.now() / 1000) + sessionSeconds;
  const payload = expires + '.' + randomBytes(16).toString('hex');
  const token = payload + '.' + signature(payload).toString('hex');
  return cookieName + '=' + token + '; Path=/; HttpOnly; Secure; SameSite=Strict; Max-Age=' + sessionSeconds;
}

function hasSession(request) {
  const token = request.headers.cookie?.split(';').map(part => part.trim())
    .find(part => part.startsWith(cookieName + '='))?.slice(cookieName.length + 1);
  const match = token?.match(/^(\d{1,12})\.([a-f0-9]{32})\.([a-f0-9]{64})$/);
  if (!match || Number(match[1]) <= Math.floor(Date.now() / 1000)) return false;
  const [, expires, nonce, signed] = match;
  return timingSafeEqual(Buffer.from(signed, 'hex'), signature(expires + '.' + nonce));
}

const html = 'text/html; charset=utf-8';
const plain = 'text/plain; charset=utf-8';
const css = 'text/css; charset=utf-8';
const js = 'text/javascript; charset=utf-8';
const assets = new Map([
  ['/', ['index.html', html]], ['/index.html', ['index.html', html]],
  ['/app.js', ['app.js', js]], ['/converter.js', ['converter.js', js]], ['/xlsx.min.js', ['xlsx.min.js', js]],
  ['/style.css', ['style.css', css]], ['/SHEETJS-LICENSE.txt', ['SHEETJS-LICENSE.txt', plain]]
]);
const loginStyle = await readFile(new URL('./unlock.css', import.meta.url));
const loginPage = await readFile(new URL('./unlock.html', import.meta.url), 'utf8');

function gate(response, status, message = '') {
  const feedback = message ? '<p class="error" role="alert">' + message + '</p>' : '';
  response.writeHead(status, {
    'Content-Type': html,
    'Content-Security-Policy': "default-src 'none'; style-src 'self'; form-action 'self'; base-uri 'none'; frame-ancestors 'none'"
  });
  response.end(loginPage.replace('<!-- feedback -->', feedback));
}

function loginAttempt(request) {
  // Render's public ingress replaces this header with the visitor's address.
  const forwarded = RENDER ? request.headers['cf-connecting-ip'] : '';
  const client = typeof forwarded === 'string' && isIP(forwarded) ? forwarded : request.socket.remoteAddress;
  const now = Date.now();
  const previous = attempts.get(client);
  if (previous && previous.until > now) return previous;
  if (attempts.size >= 10000) {
    for (const [key, bucket] of attempts) if (bucket.until <= now) attempts.delete(key);
    if (attempts.size >= 10000) return null;
  }
  const bucket = { count: 0, until: now + windowMs };
  attempts.set(client, bucket);
  return bucket;
}

async function unlock(request, response) {
  if (request.headers['sec-fetch-site'] === 'cross-site' ||
      request.headers['content-type']?.split(';')[0] !== 'application/x-www-form-urlencoded') {
    return gate(response, 403, 'Open this page and submit the password again.');
  }
  const attempt = loginAttempt(request);
  if (!attempt || attempt.count >= 10) {
    response.setHeader('Retry-After', String(Math.ceil(windowMs / 1000)));
    return gate(response, 429, 'Too many attempts. Try again in a few minutes.');
  }
  attempt.count += 1;

  const chunks = [];
  let size = 0;
  for await (const chunk of request) {
    size += chunk.length;
    if (size > 2048) {
      response.setHeader('Connection', 'close');
      return gate(response, 413, 'The password field is too long.');
    }
    chunks.push(chunk);
  }
  const guess = new URLSearchParams(Buffer.concat(chunks).toString('utf8')).get('password') ?? '';
  if (!timingSafeEqual(passwordHash(guess), expectedPassword)) return gate(response, 401, 'The password is incorrect.');
  attempt.count = 0;
  response.writeHead(303, { Location: '/', 'Set-Cookie': sessionCookie() }).end();
}

const server = createServer({ requestTimeout: 15000, headersTimeout: 10000 }, async (request, response) => {
  response.setHeader('Cache-Control', 'no-store');
  response.setHeader('X-Content-Type-Options', 'nosniff');
  response.setHeader('X-Frame-Options', 'DENY');
  response.setHeader('Referrer-Policy', 'no-referrer');
  try {
    const { pathname } = new URL(request.url, 'http://localhost');
    const read = request.method === 'GET' || request.method === 'HEAD';
    if (read && pathname === '/health') return response.writeHead(200, { 'Content-Type': plain }).end('OK');
    if (read && pathname === '/unlock.css') return response.writeHead(200, { 'Content-Type': css }).end(loginStyle);
    if (request.method === 'POST' && pathname === '/unlock') return await unlock(request, response);
    if (!read) return response.writeHead(405, { Allow: 'GET, HEAD' }).end();

    const asset = assets.get(pathname);
    if (!asset) return response.writeHead(404).end();
    if (!hasSession(request)) {
      if (pathname === '/' || pathname === '/index.html') return gate(response, 200);
      return response.writeHead(403).end();
    }
    const [file, type] = asset;
    const contents = await readFile(new URL('./dist/' + file, import.meta.url));
    response.writeHead(200, { 'Content-Type': type }).end(contents);
  } catch {
    if (!response.headersSent) response.writeHead(500);
    response.end();
  }
});

server.listen(Number(PORT), HOST);
