require('dotenv').config();
const { db, initializeDatabase } = require('../src/db');
const { hashPassword } = require('../src/auth');
const { bootstrapAdmin } = require('../src/admin-bootstrap');

bootstrapAdmin({
  email: process.env.ADMIN_EMAIL,
  password: process.env.ADMIN_PASSWORD,
  db,
  initializeDatabase,
  hashPassword,
})
  .then((result) => {
    if (result === 'created') console.log('Compte administrateur initial créé.');
    if (result === 'existing') console.log('Un compte existe déjà ; aucune modification effectuée.');
  })
  .catch((error) => {
    console.error(`Initialisation du compte administrateur impossible : ${error.message}`);
    process.exitCode = 1;
  })
  .finally(() => db.close());
