import { resolve } from 'node:path';
import { startServer } from './server.mjs';
import { readPrivateJson } from './storage.mjs';

const [configurationPath, stateDirectory, socketPath, ...extra] = process.argv.slice(2);
if (!configurationPath || !stateDirectory || !socketPath || extra.length) {
  process.stderr.write('Usage: node main.mjs PRIVATE_CONFIG_JSON STATE_DIRECTORY UNIX_SOCKET\n');
  process.exitCode = 2;
} else {
  try {
    process.umask(0o077);
    const configuration = await readPrivateJson(resolve(configurationPath));
    const server = await startServer({ configuration, stateDirectory, socketPath: resolve(socketPath) });
    process.stdout.write(JSON.stringify({ ready: true, owner_epoch: server.service.epoch }) + '\n');
    for (const signal of ['SIGINT', 'SIGTERM']) {
      process.once(signal, () => { void server.close().then(() => { process.exitCode = 0; }); });
    }
  } catch (error) {
    process.stderr.write(JSON.stringify({ error: error.code ?? 'STARTUP_FAILED' }) + '\n');
    process.exitCode = 1;
  }
}
