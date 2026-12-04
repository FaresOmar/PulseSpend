const { spawnSync } = require('node:child_process');

console.log('Deploying PulseSpend to Firebase Hosting...');

const result = spawnSync(
  'npx',
  ['--yes', 'firebase-tools', 'deploy', '--only', 'hosting', '--non-interactive'],
  {
    cwd: __dirname,
    stdio: 'inherit',
    shell: process.platform === 'win32',
  }
);

if (result.error) {
  console.error('Failed to run Firebase deploy:', result.error.message);
  process.exit(1);
}

process.exit(result.status ?? 1);
