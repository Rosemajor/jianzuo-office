import { spawn } from 'node:child_process';
import { once } from 'node:events';

const vite = spawn(process.execPath, ['node_modules/vite/bin/vite.js', '--host', '127.0.0.1'], {
  stdio: ['ignore', 'pipe', 'pipe'],
  shell: false
});

vite.stdout.on('data', (chunk) => process.stdout.write(chunk));
vite.stderr.on('data', (chunk) => process.stderr.write(chunk));

let electron;
const timer = setTimeout(() => startElectron(), 1800);

async function startElectron() {
  clearTimeout(timer);
  if (electron) return;
  electron = spawn(process.execPath, ['node_modules/electron/cli.js', '.'], {
    stdio: 'inherit',
    shell: false,
    env: { ...process.env, JIANZUO_DEV: '1' }
  });
  electron.on('exit', () => {
    vite.kill();
    process.exit();
  });
}

for (const signal of ['SIGINT', 'SIGTERM']) {
  process.on(signal, () => {
    vite.kill();
    electron?.kill();
    process.exit(0);
  });
}

await once(vite, 'exit');
