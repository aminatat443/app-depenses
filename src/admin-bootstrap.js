async function bootstrapAdmin({
  email,
  password,
  db,
  initializeDatabase,
  hashPassword,
}) {
  const normalizedEmail = String(email || '').trim().toLowerCase();
  const adminPassword = String(password || '');

  if (!normalizedEmail && !adminPassword) return 'skipped';
  if (
    normalizedEmail.length > 254
    || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(normalizedEmail)
    || adminPassword.length < 8
    || adminPassword.length > 128
  ) {
    throw new Error('Définissez une adresse ADMIN_EMAIL valide et un ADMIN_PASSWORD de 8 à 128 caractères.');
  }

  await initializeDatabase();
  const passwordHash = await hashPassword(adminPassword);
  const result = await db.prepare(`
    INSERT INTO users (email, password_hash)
    SELECT ?, ? WHERE NOT EXISTS (SELECT 1 FROM users)
    ON CONFLICT DO NOTHING
  `).run(normalizedEmail, passwordHash);

  return result.changes ? 'created' : 'existing';
}

module.exports = { bootstrapAdmin };
