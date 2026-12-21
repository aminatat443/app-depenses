const { promisify } = require('node:util');
const {
  createHash,
  randomBytes,
  scrypt,
  timingSafeEqual,
} = require('node:crypto');
const { db } = require('./db');

const scryptAsync = promisify(scrypt);
const SESSION_COOKIE = 'household_session';
const sessionDurationSeconds = 8 * 60 * 60;
const failedLogins = new Map();
const databaseManagerSessions = new Map();
const databaseManagerLoginChallenges = new Map();

const sha256 = (value) => createHash('sha256').update(value).digest('hex');

async function hashPassword(password) {
  const salt = randomBytes(16).toString('hex');
  const hash = await scryptAsync(password, salt, 64);
  return `scrypt$${salt}$${hash.toString('hex')}`;
}

async function verifyPassword(password, encoded) {
  const [algorithm, salt, expectedHex] = String(encoded || '').split('$');
  if (
    algorithm !== 'scrypt'
    || !/^[a-f0-9]{32}$/i.test(salt || '')
    || !/^[a-f0-9]{128}$/i.test(expectedHex || '')
  ) return false;
  const actual = await scryptAsync(password, salt, 64);
  const expected = Buffer.from(expectedHex, 'hex');
  return expected.length === actual.length && timingSafeEqual(expected, actual);
}

function requestCookieToken(request, name) {
  const cookies = String(request.headers.cookie || '').split(';');
  const cookie = cookies.map((item) => item.trim()).find((item) => item.startsWith(`${name}=`));
  if (!cookie) return null;
  try {
    return decodeURIComponent(cookie.slice(name.length + 1));
  } catch {
    return null;
  }
}

function cookieToken(request) {
  return requestCookieToken(request, SESSION_COOKIE);
}

function setSessionCookie(response, token) {
  const secure = process.env.NODE_ENV === 'production' ? '; Secure' : '';
  response.setHeader(
    'Set-Cookie',
    `${SESSION_COOKIE}=${encodeURIComponent(token)}; Path=/; HttpOnly; SameSite=Strict; Max-Age=${sessionDurationSeconds}${secure}`,
  );
}

function clearSessionCookie(response) {
  const secure = process.env.NODE_ENV === 'production' ? '; Secure' : '';
  response.setHeader(
    'Set-Cookie',
    `${SESSION_COOKIE}=; Path=/; HttpOnly; SameSite=Strict; Max-Age=0${secure}`,
  );
}

function loginIsLimited(ip) {
  const attempts = failedLogins.get(ip);
  if (!attempts) return false;
  if (attempts.expiresAt <= Date.now()) {
    failedLogins.delete(ip);
    return false;
  }
  return attempts.count >= 8;
}

function noteFailedLogin(ip) {
  const current = failedLogins.get(ip);
  if (!current || current.expiresAt <= Date.now()) {
    failedLogins.set(ip, { count: 1, expiresAt: Date.now() + 15 * 60 * 1000 });
    return;
  }
  current.count += 1;
}

function clearFailedLogins(ip) {
  failedLogins.delete(ip);
}

function databaseManagerConfiguration() {
  const username = String(process.env.DB_MANAGER_USERNAME || '').trim();
  const passwordHash = String(process.env.DB_MANAGER_PASSWORD_HASH || '');
  const [algorithm, salt, hash] = passwordHash.split('$');
  if (
    !username
    || username.length > 254
    || algorithm !== 'scrypt'
    || !/^[a-f0-9]{32}$/i.test(salt || '')
    || !/^[a-f0-9]{128}$/i.test(hash || '')
  ) return null;
  return { username, passwordHash };
}

function createDatabaseManagerLoginChallenge() {
  const now = Date.now();
  for (const [challenge, expiresAt] of databaseManagerLoginChallenges) {
    if (expiresAt <= now) databaseManagerLoginChallenges.delete(challenge);
  }
  while (databaseManagerLoginChallenges.size >= 1000) {
    databaseManagerLoginChallenges.delete(databaseManagerLoginChallenges.keys().next().value);
  }
  const challenge = randomBytes(32).toString('base64url');
  databaseManagerLoginChallenges.set(challenge, now + 10 * 60 * 1000);
  return challenge;
}

function consumeDatabaseManagerLoginChallenge(challenge, cookieChallenge) {
  const candidate = String(challenge || '');
  if (!candidate || candidate !== String(cookieChallenge || '')) return false;
  const expiresAt = databaseManagerLoginChallenges.get(candidate);
  databaseManagerLoginChallenges.delete(candidate);
  return Boolean(expiresAt && expiresAt > Date.now());
}

function databaseManagerLoginChallengeCookie(request) {
  return requestCookieToken(request, 'db_manager_login_challenge');
}

function createDatabaseManagerSession() {
  const configuration = databaseManagerConfiguration();
  if (!configuration) return null;
  const token = randomBytes(32).toString('base64url');
  const csrfToken = randomBytes(32).toString('base64url');
  databaseManagerSessions.set(sha256(token), {
    username: configuration.username,
    configurationHash: sha256(`${configuration.username}\0${configuration.passwordHash}`),
    csrfToken,
    expiresAt: Date.now() + sessionDurationSeconds * 1000,
  });
  return { token, csrfToken };
}

function resolveDatabaseManagerSession(request) {
  const token = cookieToken(request);
  if (!token || token.length > 200) return null;
  const tokenHash = sha256(token);
  const session = databaseManagerSessions.get(tokenHash);
  if (!session) return null;
  const configuration = databaseManagerConfiguration();
  const configurationHash = configuration
    ? sha256(`${configuration.username}\0${configuration.passwordHash}`)
    : null;
  if (
    session.expiresAt <= Date.now()
    || session.configurationHash !== configurationHash
  ) {
    databaseManagerSessions.delete(tokenHash);
    return null;
  }
  return {
    user: { id: null, username: session.username, role: 'db_manager' },
    csrfToken: session.csrfToken,
  };
}

function isValidDatabaseManagerCsrf(request, candidate) {
  const session = resolveDatabaseManagerSession(request);
  if (!session || typeof candidate !== 'string') return false;
  const expected = Buffer.from(session.csrfToken);
  const actual = Buffer.from(candidate);
  return expected.length === actual.length && timingSafeEqual(expected, actual);
}

function deleteDatabaseManagerSession(request) {
  const token = cookieToken(request);
  if (token) databaseManagerSessions.delete(sha256(token));
}

async function resolveSession(request) {
  const token = cookieToken(request);
  if (!token || token.length > 200) return null;
  return db.prepare(`
    SELECT u.id, u.email, u.role, s.token_hash
    FROM user_sessions s
    JOIN users u ON u.id = s.user_id
    WHERE s.token_hash = ? AND s.expires_at > CURRENT_TIMESTAMP AND u.is_active = TRUE
  `).get(sha256(token));
}

async function createSession(userId) {
  const token = randomBytes(32).toString('base64url');
  await db.prepare(`
    INSERT INTO user_sessions (token_hash, user_id, expires_at)
    VALUES (?, ?, CURRENT_TIMESTAMP + INTERVAL '8 hours')
  `).run(sha256(token), userId);
  return token;
}

async function deleteSession(request) {
  const token = cookieToken(request);
  if (token) {
    await db.prepare('DELETE FROM user_sessions WHERE token_hash = ?').run(sha256(token));
  }
}

function safeRedirect(value) {
  const target = String(value || '/');
  return target.startsWith('/') && !target.startsWith('//') && !target.includes('\\')
    ? target
    : '/';
}

module.exports = {
  clearFailedLogins,
  clearSessionCookie,
  consumeDatabaseManagerLoginChallenge,
  createSession,
  createDatabaseManagerLoginChallenge,
  createDatabaseManagerSession,
  databaseManagerConfiguration,
  databaseManagerLoginChallengeCookie,
  deleteDatabaseManagerSession,
  deleteSession,
  hashPassword,
  isValidDatabaseManagerCsrf,
  loginIsLimited,
  noteFailedLogin,
  resolveDatabaseManagerSession,
  resolveSession,
  safeRedirect,
  SESSION_COOKIE,
  setSessionCookie,
  verifyPassword,
};
