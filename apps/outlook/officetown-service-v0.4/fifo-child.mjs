// Isolated startup probe for fifo.test.mjs. Never used by the service entrypoint.
import { createService } from './core.mjs';
import { createLabConfiguration } from './fixture.mjs';

process.send({ phase: 'starting' });
try {
  const service = await createService({
    configuration: createLabConfiguration(), stateDirectory: process.argv[2],
  });
  await service.close();
  process.send({ phase: 'result', code: 'UNEXPECTED_ACCEPTANCE' });
} catch (error) {
  process.send({ phase: 'result', code: error.code ?? error.name });
} finally {
  process.disconnect();
}
