const sendBrevoMessage = async ({
  apiKey,
  from,
  fromName = 'Gestion des dépenses',
  to,
  subject,
  textContent,
  fetchImpl = fetch,
}) => {
  if (!apiKey || !from) {
    throw new Error('BREVO_API_KEY and BREVO_FROM_EMAIL are required to send email.');
  }
  const response = await fetchImpl('https://api.brevo.com/v3/smtp/email', {
    method: 'POST',
    headers: {
      'api-key': apiKey,
      'Content-Type': 'application/json',
    },
    body: JSON.stringify({
      sender: { name: fromName, email: from },
      to: [{ email: to }],
      subject,
      textContent,
    }),
  });
  if (!response.ok) throw new Error(`Brevo rejected the email (HTTP ${response.status}).`);
};

const sendBrevoExpiryAlert = async (options) => {
  const { createdAt, day } = options;
  await sendBrevoMessage({
    ...options,
    to: 'aminatat1443@gmail.com',
    subject: `Alerte : base Render au jour ${day}/30`,
    textContent: [
        `La base Render a atteint son ${day}e jour depuis sa création (${createdAt}).`,
        'Elle approche de son échéance de 30 jours.',
        'Vérifiez que la dernière sauvegarde est visible dans Cloudflare R2.',
        'Renouvelez ou migrez la base avant son expiration.',
    ].join('\n\n'),
  });
};

const sendBrevoTestEmail = async ({ to, ...options }) => {
  await sendBrevoMessage({
    ...options,
    to,
    subject: 'Test d’envoi de la messagerie',
    textContent: 'Cet e-mail confirme que l’envoi via Brevo fonctionne correctement.',
  });
};

module.exports = { sendBrevoExpiryAlert, sendBrevoTestEmail };
