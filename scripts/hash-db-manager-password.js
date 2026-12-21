const { hashPassword } = require('../src/auth');

const input = process.stdin;
if (!input.isTTY || typeof input.setRawMode !== 'function') {
  process.stderr.write('Ce script doit être exécuté dans un terminal interactif.\n');
  process.exitCode = 1;
} else {
  let password = '';
  let finished = false;
  process.stdout.write('Nouveau mot de passe du gestionnaire : ');
  input.setRawMode(true);
  input.setEncoding('utf8');
  input.resume();
  input.on('data', async (chunk) => {
    for (const character of chunk) {
      if (finished) break;
      if (character === '\u0003') {
        finished = true;
        input.setRawMode(false);
        process.stdout.write('\nAnnulé.\n');
        process.exitCode = 1;
        input.pause();
        password = '';
        break;
      }
      if (character === '\r' || character === '\n') {
        finished = true;
        input.setRawMode(false);
        input.pause();
        process.stdout.write('\n');
        if (password.length < 8) {
          process.stderr.write('Le mot de passe doit contenir au moins 8 caractères.\n');
          process.exitCode = 1;
          password = '';
          break;
        }
        try {
          process.stdout.write(`${await hashPassword(password)}\n`);
        } catch {
          process.stderr.write('Impossible de calculer le hash du mot de passe.\n');
          process.exitCode = 1;
        } finally {
          password = '';
        }
        break;
      }
      if (character === '\u007f' || character === '\b') {
        password = password.slice(0, -1);
        continue;
      }
      password += character;
    }
  });
}
