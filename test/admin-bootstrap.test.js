const test = require('node:test');
const assert = require('node:assert/strict');
const { bootstrapAdmin } = require('../src/admin-bootstrap');

test('admin bootstrap skips when no credentials are configured', async () => {
  let initialized = false;
  const result = await bootstrapAdmin({
    email: '',
    password: '',
    db: {},
    initializeDatabase: async () => { initialized = true; },
    hashPassword: async () => assert.fail('Must not hash a password without configuration.'),
  });

  assert.equal(result, 'skipped');
  assert.equal(initialized, false);
});

test('admin bootstrap validates credentials before initializing the database', async () => {
  let initialized = false;
  await assert.rejects(bootstrapAdmin({
    email: 'not-an-email',
    password: 'short',
    db: {},
    initializeDatabase: async () => { initialized = true; },
    hashPassword: async () => 'unused',
  }), /ADMIN_EMAIL/);
  assert.equal(initialized, false);
});

test('admin bootstrap creates only the first admin and hashes the configured password', async () => {
  let initialized = false;
  let query;
  let parameters;
  const result = await bootstrapAdmin({
    email: ' Admin@Example.com ',
    password: 'secure-password',
    db: {
      prepare(sql) {
        query = sql;
        return {
          async run(...args) {
            parameters = args;
            return { changes: 1 };
          },
        };
      },
    },
    initializeDatabase: async () => { initialized = true; },
    hashPassword: async (password) => `hashed:${password}`,
  });

  assert.equal(result, 'created');
  assert.equal(initialized, true);
  assert.match(query, /WHERE NOT EXISTS \(SELECT 1 FROM users\)/);
  assert.match(query, /ON CONFLICT DO NOTHING/);
  assert.deepEqual(parameters, ['admin@example.com', 'hashed:secure-password']);
});

test('admin bootstrap leaves an existing admin unchanged', async () => {
  const result = await bootstrapAdmin({
    email: 'admin@example.com',
    password: 'secure-password',
    db: {
      prepare() {
        return { async run() { return { changes: 0 }; } };
      },
    },
    initializeDatabase: async () => {},
    hashPassword: async () => 'hashed-password',
  });

  assert.equal(result, 'existing');
});
