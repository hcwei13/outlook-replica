import { createServer } from 'node:net';
import { lstat, unlink } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';
import { acquireLease } from './lease.mjs';
import { createService } from './core.mjs';
import { privateDirectory, privateSocket } from './storage.mjs';
import { LIMITS, ServiceError, identifier, requireCondition } from './protocol.mjs';

export async function startServer({ configuration, stateDirectory, socketPath }) {
  requireCondition(typeof socketPath === 'string' && socketPath === resolve(socketPath)
    && Buffer.byteLength(socketPath) <= 100, 'INVALID_SOCKET_PATH');
  await privateDirectory(dirname(socketPath));
  const socketLease = await acquireLease(socketPath + '.lock');
  let service;
  let server;
  const connections = new Set();
  try {
    service = await createService({ configuration, stateDirectory });
    try {
      const previous = await lstat(socketPath);
      requireCondition(previous.isSocket() && previous.uid === process.getuid(), 'UNSAFE_SOCKET_PATH');
      await unlink(socketPath); // Only our leased, stale Unix socket; no data files.
    } catch (error) { if (error.code !== 'ENOENT') throw error; }
    server = createServer(socket => {
      if (connections.size >= LIMITS.connections) { socket.destroy(); return; }
      connections.add(socket);
      socket.on('close', () => connections.delete(socket));
      socket.on('error', () => {});
      socket.setTimeout(LIMITS.idleMilliseconds, () => socket.destroy());
      let buffer = Buffer.alloc(0);
      let admitted = false;
      socket.on('data', chunk => {
        if (admitted) { socket.destroy(); return; }
        if (buffer.length + chunk.length > LIMITS.requestBytes) { socket.destroy(); return; }
        buffer = Buffer.concat([buffer, chunk]);
        const newline = buffer.indexOf(10);
        if (newline < 0) return;
        // One request per connection. Reject pipelined or smuggled frames.
        if (newline !== buffer.length - 1) { socket.destroy(); return; }
        admitted = true;
        void dispatch(buffer.subarray(0, newline), socket);
      });
    });

    async function dispatch(bytes, socket) {
      let id = null;
      let response;
      try {
        socketLease.assertHeld();
        const request = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes));
        id = identifier(request?.id) ? request.id : null;
        const result = await service.request(request);
        response = { id, result };
      } catch (error) {
        response = { id, error: { code: error instanceof ServiceError ? error.code : 'OWNER_ERROR',
          message: error instanceof ServiceError ? error.message : 'Owner rejected request; inspect the original operation.' } };
      }
      let frame = JSON.stringify(response) + '\n';
      if (Buffer.byteLength(frame) > LIMITS.responseBytes) frame = JSON.stringify({ id,
        error: { code: 'RESPONSE_LIMIT', message: 'Response withheld; no rollback is asserted.' } }) + '\n';
      if (!socket.destroyed) socket.end(frame);
    }

    await new Promise((resolveListen, reject) => {
      server.once('error', reject);
      server.listen(socketPath, resolveListen);
    });
    await privateSocket(socketPath);
    let closed = false;
    return {
      service, socketPath,
      async close() {
        if (closed) return;
        closed = true;
        const stopped = new Promise(resolveStop => server.close(resolveStop));
        for (const connection of connections) connection.destroy();
        await stopped;
        await service.close();
        await socketLease.release();
      },
    };
  } catch (error) {
    for (const connection of connections) connection.destroy();
    if (server?.listening) await new Promise(resolveStop => server.close(resolveStop));
    await service?.close();
    await socketLease.release();
    throw error;
  }
}
