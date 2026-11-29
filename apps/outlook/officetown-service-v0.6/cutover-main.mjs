import { resolve } from 'node:path';
import { strictJson } from '../officetown-service-v0.4/authority.mjs';
import { fields, requireCondition } from './protocol.mjs';
import { prepareLegacyCutover } from './migration.mjs';

const [requestPath, ...extra] = process.argv.slice(2);
try {
  process.umask(0o077);
  requireCondition(requestPath && extra.length === 0, 'INVALID_CUTOVER_ARGUMENTS');
  const request = await strictJson(resolve(requestPath));
  requireCondition(fields(request, ['configuration', 'sourceDirectory', 'targetDirectory', 'migrationId', 'authorityPath']),
    'INVALID_CUTOVER_REQUEST');
  const report = await prepareLegacyCutover(request);
  process.stdout.write(JSON.stringify(report) + '\n');
} catch (error) {
  process.stderr.write(JSON.stringify({ error: error.code ?? 'CUTOVER_FAILED' }) + '\n');
  process.exitCode = 1;
}
