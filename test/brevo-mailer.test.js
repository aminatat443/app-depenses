const test = require('node:test');
const assert = require('node:assert/strict');
const {
  sendBrevoExpiryAlert,
  sendBrevoTestEmail,
} = require('../src/brevo-mailer');

test('test email uses the recipient entered by the administrator', async () => {
  let payload;
  await sendBrevoTestEmail({
    apiKey: 'test-key',
    from: 'verified@example.com',
    fromName: 'Household app',
    to: 'recipient@example.com',
    fetchImpl: async (url, options) => {
      assert.equal(url, 'https://api.brevo.com/v3/smtp/email');
      payload = JSON.parse(options.body);
      return { ok: true };
    },
  });
  assert.deepEqual(payload, {
    sender: { name: 'Household app', email: 'verified@example.com' },
    to: [{ email: 'recipient@example.com' }],
    subject: 'Test d’envoi de la messagerie',
    textContent: 'Cet e-mail confirme que l’envoi via Brevo fonctionne correctement.',
  });
});

test('expiry alert is sent to the configured Brevo sender and requested recipient', async () => {
  let request;
  await sendBrevoExpiryAlert({
    apiKey: 'test-key',
    from: 'verified@example.com',
    fromName: 'Household app',
    createdAt: '2026-12-17',
    day: 28,
    fetchImpl: async (url, options) => {
      request = { url, options };
      return { ok: true };
    },
  });

  assert.equal(request.url, 'https://api.brevo.com/v3/smtp/email');
  assert.equal(request.options.method, 'POST');
  assert.equal(request.options.headers['api-key'], 'test-key');
  assert.deepEqual(JSON.parse(request.options.body), {
    sender: { name: 'Household app', email: 'verified@example.com' },
    to: [{ email: 'aminatat1443@gmail.com' }],
    subject: 'Alerte : base Render au jour 28/30',
    textContent: [
      'La base Render a atteint son 28e jour depuis sa création (2026-12-17).',
      'Elle approche de son échéance de 30 jours.',
      'Vérifiez que la dernière sauvegarde est visible dans Cloudflare R2.',
      'Renouvelez ou migrez la base avant son expiration.',
    ].join('\n\n'),
  });
});

test('expiry alert reports missing Brevo configuration and API errors', async () => {
  await assert.rejects(sendBrevoExpiryAlert({
    apiKey: '',
    from: '',
    createdAt: '2026-12-17',
    day: 28,
  }), /BREVO_API_KEY and BREVO_FROM_EMAIL/);

  await assert.rejects(sendBrevoExpiryAlert({
    apiKey: 'test-key',
    from: 'verified@example.com',
    createdAt: '2026-12-17',
    day: 28,
    fetchImpl: async () => ({ ok: false, status: 401 }),
  }), /Brevo rejected the email \(HTTP 401\)/);
});
