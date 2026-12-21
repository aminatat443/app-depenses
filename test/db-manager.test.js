const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { Readable } = require('node:stream');
const { S3Client } = require('@aws-sdk/client-s3');

const testDataDir = fs.mkdtempSync(path.join(os.tmpdir(), 'app-depenses-db-manager-test-'));
const appDataDir = path.join(testDataDir, 'data');
const fakeBinDir = path.join(testDataDir, 'bin');
const restoreMarker = path.join(testDataDir, 'restore-args.json');
process.env.DATABASE_URL = '';
process.env.PGHOST = '127.0.0.1';
process.env.PGPORT = '1';
process.env.PGCONNECT_TIMEOUT = '200';
process.env.PGDATABASE = 'unavailable_db_manager_test';
process.env.PGUSER = 'test';
process.env.APP_DATA_DIR = appDataDir;
process.env.RESTORE_MARKER = restoreMarker;
process.env.R2_BUCKET = 'test-backup-bucket';
process.env.R2_ACCOUNT_ID = 'test-account';
process.env.R2_ACCESS_KEY_ID = 'test-access-key';
process.env.R2_SECRET_ACCESS_KEY = 'test-secret-key';

const { hashPassword, SESSION_COOKIE } = require('../src/auth');
let app;
let db;
let server;
let baseUrl;
let managerCookie;
let managerCsrfToken;
const backupName = 'recovery-test.dump';
const remoteBackupName = 'cloud-recovery.dump';
const originalS3Send = S3Client.prototype.send;
S3Client.prototype.send = async function send(command) {
  if (command.constructor.name === 'ListObjectsV2Command') {
    return {
      Contents: [
        { Key: `backups/${remoteBackupName}`, Size: 2048, LastModified: new Date('2026-12-01T10:00:00Z') },
        { Key: 'backups/readme.txt', Size: 25, LastModified: new Date('2026-12-02T10:00:00Z') },
      ],
      IsTruncated: false,
    };
  }
  if (command.constructor.name === 'GetObjectCommand') {
    return { Body: Readable.from(['mock PostgreSQL custom archive']) };
  }
  throw new Error('Unexpected mocked S3 command.');
};

test.before(async () => {
  process.env.DB_MANAGER_USERNAME = 'recovery-user';
  process.env.DB_MANAGER_PASSWORD_HASH = await hashPassword('recovery-test-password');

  fs.mkdirSync(fakeBinDir, { recursive: true });
  const fakePgRestore = path.join(fakeBinDir, 'pg_restore');
  fs.writeFileSync(fakePgRestore, [
    '#!/usr/bin/env node',
    "require('node:fs').writeFileSync(process.env.RESTORE_MARKER, JSON.stringify(process.argv.slice(2)));",
    '',
  ].join('\n'));
  fs.chmodSync(fakePgRestore, 0o755);
  process.env.PATH = `${fakeBinDir}${path.delimiter}${process.env.PATH}`;

  ({ app, db } = require('../src/app'));
  server = app.listen(0);
  await new Promise((resolve) => server.once('listening', resolve));
  baseUrl = `http://127.0.0.1:${server.address().port}`;
  await assert.rejects(require('../src/app').initialization);
  fs.mkdirSync(path.join(appDataDir, 'backups'), { recursive: true });
  fs.writeFileSync(path.join(appDataDir, 'backups', backupName), 'test dump');
});

test.after(async () => {
  if (server) await new Promise((resolve) => server.close(resolve));
  if (db) await db.close();
  S3Client.prototype.send = originalS3Send;
  fs.rmSync(testDataDir, { recursive: true, force: true });
});

async function getLoginChallenge() {
  const response = await fetch(`${baseUrl}/login`);
  assert.equal(response.status, 200);
  const html = await response.text();
  const challenge = html.match(/name="challenge" value="([^"]+)"/)?.[1];
  assert.ok(challenge);
  const cookie = response.headers.get('set-cookie')?.split(';')[0];
  assert.ok(cookie?.startsWith('db_manager_login_challenge='));
  return { challenge, cookie };
}

async function login(username = 'recovery-user', password = 'recovery-test-password') {
  const loginChallenge = await getLoginChallenge();
  const response = await fetch(`${baseUrl}/login`, {
    method: 'POST',
    headers: {
      Cookie: loginChallenge.cookie,
      'Content-Type': 'application/x-www-form-urlencoded',
    },
    body: new URLSearchParams({
      challenge: loginChallenge.challenge,
      identifier: username,
      password,
    }),
    redirect: 'manual',
  });
  return response;
}

test('emergency login and diagnostics work while PostgreSQL is unavailable', async () => {
  const response = await fetch(`${baseUrl}/login`);
  assert.equal(response.status, 200);
  const loginPage = await response.text();
  assert.match(loginPage, /Connectez-vous pour accéder à l’application/);
  assert.match(loginPage, /Base de données indisponible/);
  assert.equal((loginPage.match(/<form\b/g) || []).length, 1);

  const authenticated = await login();
  assert.equal(authenticated.status, 302);
  assert.equal(authenticated.headers.get('location'), '/');
  managerCookie = authenticated.headers.get('set-cookie').split(';')[0];

  const legacyManagerHome = await fetch(`${baseUrl}/db-manager`, {
    headers: { Cookie: managerCookie },
    redirect: 'manual',
  });
  assert.equal(legacyManagerHome.status, 302);
  assert.equal(legacyManagerHome.headers.get('location'), '/');

  const diagnostics = await fetch(`${baseUrl}/backup`, {
    headers: { Cookie: managerCookie },
  });
  assert.equal(diagnostics.status, 200);
  const html = await diagnostics.text();
  assert.match(html, /État de la base/);
  assert.match(html, new RegExp(backupName));
  assert.match(html, new RegExp(remoteBackupName));
  assert.match(html, /Cloudflare R2/);
  assert.ok(html.indexOf('Sauvegardes Cloudflare R2') < html.indexOf('Historique des sauvegardes'));
  assert.doesNotMatch(html, /\/expenses|\/categories|\/account/);
  assert.doesNotMatch(html, /global-search/);
  assert.doesNotMatch(html, /data-modal-confirm="\/backup\/create"/);
  managerCsrfToken = html.match(/name="csrfToken" value="([^"]+)"/)?.[1];
  assert.ok(managerCsrfToken);
});

test('incorrect credentials are rejected without creating a session', async () => {
  const response = await login('recovery-user', 'incorrect-password');
  assert.equal(response.status, 401);
  const html = await response.text();
  assert.match(html, /Identifiant ou mot de passe incorrect/);
  assert.doesNotMatch(html, /incorrect-password/);
  assert.doesNotMatch(response.headers.get('set-cookie'), new RegExp(`^${SESSION_COOKIE}=`));
});

test('database manager accepts an eight-character password', async () => {
  const configuredHash = process.env.DB_MANAGER_PASSWORD_HASH;
  process.env.DB_MANAGER_PASSWORD_HASH = await hashPassword('12345678');
  try {
    const response = await login('recovery-user', '12345678');
    assert.equal(response.status, 302);
      assert.equal(response.headers.get('location'), '/');
  } finally {
    process.env.DB_MANAGER_PASSWORD_HASH = configuredHash;
  }
});

test('database manager username matching is case-insensitive', async () => {
  const configuredUsername = process.env.DB_MANAGER_USERNAME;
  process.env.DB_MANAGER_USERNAME = 'Recovery-User';
  try {
    const response = await login('recovery-user', 'recovery-test-password');
    assert.equal(response.status, 302);
    assert.equal(response.headers.get('location'), '/');
  } finally {
    process.env.DB_MANAGER_USERNAME = configuredUsername;
  }
});

test('missing configuration produces an explicit refusal', async () => {
  const configuredHash = process.env.DB_MANAGER_PASSWORD_HASH;
  try {
    for (const invalidHash of ['', 'not-a-scrypt-hash']) {
      process.env.DB_MANAGER_PASSWORD_HASH = invalidHash;
      const response = await fetch(`${baseUrl}/login`);
      assert.equal(response.status, 200);
      assert.match(await response.text(), /DB_MANAGER_USERNAME et DB_MANAGER_PASSWORD_HASH/);
    }
  } finally {
    process.env.DB_MANAGER_PASSWORD_HASH = configuredHash;
  }
});

test('manager reaches the administrator interface and backup recovery while PostgreSQL is unavailable', async () => {
  assert.ok(managerCookie);
  const overview = await fetch(`${baseUrl}/`, {
    headers: { Cookie: managerCookie },
    redirect: 'manual',
  });
  assert.equal(overview.status, 503);
  const overviewHtml = await overview.text();
  assert.match(overviewHtml, /Vue d’ensemble/);
  assert.match(overviewHtml, /Dépenses/);
  assert.match(overviewHtml, /Revenus mensuels/);
  assert.doesNotMatch(overviewHtml, /class="page-alert"/);
  assert.match(overviewHtml, /données sont temporairement indisponibles/);
  assert.doesNotMatch(overviewHtml, /compte administrateur n’existe pas/i);
  assert.doesNotMatch(overviewHtml, /administrateur absent/i);
  assert.match(overviewHtml, /href="\/backup"/);
  assert.match(overviewHtml, /action="\/db-manager\/logout"/);
  assert.match(overviewHtml, new RegExp(managerCsrfToken));

  const backupPage = await fetch(`${baseUrl}/backup`, {
    headers: { Cookie: managerCookie },
    redirect: 'manual',
  });
  assert.equal(backupPage.status, 200);
  for (const route of ['/account', '/expenses', '/categories']) {
    const response = await fetch(`${baseUrl}${route}`, {
      headers: { Cookie: managerCookie },
      redirect: 'manual',
    });
    assert.equal(response.status, 503);
  }
  const createBackup = await fetch(`${baseUrl}/backup/create`, {
    method: 'POST',
    headers: { Cookie: managerCookie },
    redirect: 'manual',
  });
  assert.equal(createBackup.status, 503);
});

test('restore requires the session CSRF token and invokes pg_restore', async () => {
  assert.ok(managerCookie);
  const withoutToken = await fetch(`${baseUrl}/backup/restore/${backupName}`, {
    method: 'POST',
    headers: {
      Cookie: managerCookie,
      'Content-Type': 'application/x-www-form-urlencoded',
    },
    body: '',
    redirect: 'manual',
  });
  assert.equal(withoutToken.status, 403);
  assert.equal(fs.existsSync(restoreMarker), false);

  const restore = await fetch(`${baseUrl}/backup/restore/${backupName}`, {
    method: 'POST',
    headers: {
      Cookie: managerCookie,
      'Content-Type': 'application/x-www-form-urlencoded',
    },
    body: new URLSearchParams({ csrfToken: managerCsrfToken }),
    redirect: 'manual',
  });
  assert.equal(restore.status, 503);
  assert.match(await restore.text(), /restauration a été exécutée/i);
  const restoreArgs = JSON.parse(fs.readFileSync(restoreMarker, 'utf8'));
  assert.ok(restoreArgs.includes(path.join(appDataDir, 'backups', backupName)));
});

test('manager can restore a listed Cloudflare R2 backup', async () => {
  const restore = await fetch(`${baseUrl}/backup/restore-cloud/${remoteBackupName}`, {
    method: 'POST',
    headers: {
      Cookie: managerCookie,
      'Content-Type': 'application/x-www-form-urlencoded',
    },
    body: new URLSearchParams({ csrfToken: managerCsrfToken }),
    redirect: 'manual',
  });
  assert.equal(restore.status, 503);
  assert.match(await restore.text(), /La sauvegarde R2 a été restaurée/);
  const restoreArgs = JSON.parse(fs.readFileSync(restoreMarker, 'utf8'));
  const downloadedFile = restoreArgs.at(-1);
  assert.match(downloadedFile, /\.restore-[0-9a-f-]+\.dump$/);
  assert.equal(fs.existsSync(downloadedFile), false);
});

test('unknown account paths do not expose application routes', async () => {
  const response = await fetch(`${baseUrl}/db-manager/users`, {
    headers: { Cookie: managerCookie },
    redirect: 'manual',
  });
  assert.equal(response.status, 404);
});
