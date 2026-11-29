import { createHmac, timingSafeEqual } from 'node:crypto';
import { constants } from 'node:fs';
import { lstat, open, readdir, statfs } from 'node:fs/promises';
import { join } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { gzipSync, gunzipSync } from 'node:zlib';
import { canonical, digest, fields, requireCondition } from './protocol.mjs';
export { privateDirectory, privateSocket, publishInitialFiles, readPrivateJson, writePrivateJson }
  from '../officetown-service-v0.4/storage.mjs';

export const STORAGE_FORMAT = 'officetown-outlook-segmented-state/1';
export const STORAGE_LIMITS = Object.freeze({ database_bytes: 1024 ** 3,
  total_directory_bytes: 2 * 1024 ** 3, active_checkpoint_bytes: 128 * 1024 ** 2,
  transaction_bytes: 64 * 1024 ** 2, transaction_reserve_bytes: 256 * 1024 ** 2 });
const DATABASE = 'store-v6.sqlite';
const hash = value => typeof value === 'string' && /^[a-f0-9]{64}$/.test(value);

// Every regular file counts, including SQLite WAL/SHM, interrupted temporaries
// and operator backups. An unexpected symlink/device is never followed.
async function usage(directory) {
  let total = 0, database = 0;
  for (const name of await readdir(directory)) {
    const info = await lstat(join(directory, name));
    requireCondition(info.isFile() && !info.isSymbolicLink() && info.uid === process.getuid()
      && info.nlink === 1 && (info.mode & 0o077) === 0, 'INVALID_PRIVATE_FILE');
    total += info.size;
    if (name === DATABASE) database = info.size;
  }
  const filesystem = await statfs(directory);
  return { database_bytes: database, total_directory_bytes: total,
    free_bytes: filesystem.bavail * filesystem.bsize };
}

export async function createSegmentedStorage({ directory, key, configurationHash, epoch, assertHeld, fresh }) {
  await usage(directory);
  const path = join(directory, DATABASE);
  if (fresh) {
    const file = await open(path, constants.O_WRONLY | constants.O_CREAT | constants.O_EXCL | constants.O_NOFOLLOW, 0o600);
    await file.sync(); await file.close();
  } else {
    const info = await lstat(path);
    requireCondition(info.isFile() && !info.isSymbolicLink() && info.uid === process.getuid()
      && info.nlink === 1 && (info.mode & 0o077) === 0, 'INVALID_PRIVATE_FILE');
  }
  const database = new DatabaseSync(path);
  const heads = new Map();
  function sign(value) { return createHmac('sha256', key).update(canonical(value)).digest('hex'); }
  function pack(value) {
    const json = JSON.stringify(value);
    requireCondition(Buffer.byteLength(json) <= STORAGE_LIMITS.active_checkpoint_bytes, 'CHECKPOINT_CAPACITY');
    return { data: gzipSync(json), mac: sign(value) };
  }
  function unpack(row) {
    requireCondition(row && hash(row.mac) && row.data.byteLength <= STORAGE_LIMITS.transaction_bytes, 'STORAGE_INTEGRITY');
    const value = JSON.parse(gunzipSync(row.data, { maxOutputLength: STORAGE_LIMITS.active_checkpoint_bytes }));
    requireCondition(timingSafeEqual(Buffer.from(row.mac, 'hex'), Buffer.from(sign(value), 'hex')), 'STORAGE_INTEGRITY');
    return value;
  }
  function bound(value, mailbox, kind) {
    requireCondition(value.format === STORAGE_FORMAT && value.configuration_hash === configurationHash
      && value.mailbox_id === mailbox && value.kind === kind
      && Number.isSafeInteger(value.generation) && value.generation > 0, 'STORAGE_BINDING_MISMATCH');
    return value;
  }
  function counts(mailbox, manifest) {
    const receipts = database.prepare('SELECT count(*) AS n FROM receipts WHERE mailbox=?').get(mailbox).n;
    const segments = database.prepare('SELECT count(*) AS n FROM segments WHERE mailbox=?').get(mailbox).n;
    requireCondition(receipts === manifest.receipt_count && segments === manifest.generation, 'STORAGE_INTEGRITY');
  }
  try {
    database.exec('PRAGMA page_size=4096; PRAGMA max_page_count=262144; PRAGMA synchronous=FULL; PRAGMA journal_mode=WAL; PRAGMA wal_autocheckpoint=256; PRAGMA busy_timeout=0; PRAGMA trusted_schema=OFF;');
    if (fresh) database.exec(`
      CREATE TABLE heads(mailbox TEXT PRIMARY KEY, data BLOB NOT NULL, mac TEXT NOT NULL) WITHOUT ROWID;
      CREATE TABLE segments(mailbox TEXT NOT NULL, generation INTEGER NOT NULL, data BLOB NOT NULL, mac TEXT NOT NULL,
        PRIMARY KEY(mailbox,generation)) WITHOUT ROWID;
      CREATE TABLE receipts(mailbox TEXT NOT NULL, operation_key TEXT NOT NULL, data BLOB NOT NULL, mac TEXT NOT NULL,
        PRIMARY KEY(mailbox,operation_key)) WITHOUT ROWID;
    `);
    requireCondition(database.prepare('PRAGMA quick_check').get().quick_check === 'ok', 'STORAGE_INTEGRITY');
    for (const row of database.prepare('SELECT mailbox,data,mac FROM heads').iterate()) {
      const saved = bound(unpack(row), row.mailbox, 'head');
      requireCondition(fields(saved, ['format','configuration_hash','mailbox_id','kind','generation','owner_epoch',
        'parent','history_head','receipt_count','active_sha256','active'])
        && hash(saved.active_sha256) && digest(saved.active) === saved.active_sha256
        && Number.isSafeInteger(saved.receipt_count) && saved.receipt_count >= 0, 'STORAGE_INTEGRITY');
      counts(row.mailbox, saved);
      const last = bound(unpack(database.prepare('SELECT data,mac FROM segments WHERE mailbox=? AND generation=?')
        .get(row.mailbox, saved.generation)), row.mailbox, 'segment');
      requireCondition(digest(last) === saved.history_head, 'STORAGE_INTEGRITY');
      heads.set(row.mailbox, { ...saved, active: undefined });
    }
  } catch (error) { database.close(); throw error; }

  function readHead(mailbox) {
    const row = database.prepare('SELECT data,mac FROM heads WHERE mailbox=?').get(mailbox);
    if (!row) { requireCondition(!heads.has(mailbox), 'STORAGE_INTEGRITY'); return null; }
    const saved = bound(unpack(row), mailbox, 'head');
    requireCondition(digest(saved.active) === saved.active_sha256, 'STORAGE_INTEGRITY');
    return saved;
  }
  async function admit() {
    assertHeld();
    const current = await usage(directory), reserve = STORAGE_LIMITS.transaction_reserve_bytes;
    requireCondition(current.database_bytes + reserve <= STORAGE_LIMITS.database_bytes
      && current.total_directory_bytes + reserve <= STORAGE_LIMITS.total_directory_bytes
      && current.free_bytes >= reserve, 'STORAGE_CAPACITY');
    assertHeld();
  }
  function prepare(mailbox, active, history, receipts = []) {
    const previous = heads.get(mailbox), generation = (previous?.generation ?? 0) + 1;
    requireCondition(Number.isSafeInteger(generation), 'STORAGE_CAPACITY');
    const common = { format: STORAGE_FORMAT, configuration_hash: configurationHash,
      mailbox_id: mailbox, generation, owner_epoch: epoch };
    const segment = { ...common, kind: 'segment', parent: previous?.history_head ?? null, history };
    const head = { ...common, kind: 'head', parent: previous ? digest(previous) : null,
      history_head: digest(segment), receipt_count: (previous?.receipt_count ?? 0) + receipts.length,
      active_sha256: digest(active), active };
    const packed = { mailbox, generation, head, headRow: pack(head), segmentRow: pack(segment),
      receipts: receipts.map(receipt => ({ key: receipt.key,
        ...pack({ ...common, kind: 'receipt', operation_key: receipt.key, receipt: receipt.value }) })) };
    const bytes = preparedBytes(packed);
    requireCondition(bytes <= STORAGE_LIMITS.transaction_bytes, 'CHECKPOINT_CAPACITY');
    return packed;
  }
  function preparedBytes(item) {
    return item.headRow.data.length + item.segmentRow.data.length
      + item.receipts.reduce((total, receipt) => total + receipt.data.length, 0);
  }
  function commitPrepared(items) {
    assertHeld();
    database.exec('BEGIN IMMEDIATE');
    try {
      for (const item of items) {
        const previous = heads.get(item.mailbox);
        if (previous) counts(item.mailbox, previous);
        database.prepare('INSERT INTO segments(mailbox,generation,data,mac) VALUES(?,?,?,?)')
          .run(item.mailbox, item.generation, item.segmentRow.data, item.segmentRow.mac);
        for (const receipt of item.receipts) database.prepare('INSERT INTO receipts(mailbox,operation_key,data,mac) VALUES(?,?,?,?)')
          .run(item.mailbox, receipt.key, receipt.data, receipt.mac);
        database.prepare('INSERT OR REPLACE INTO heads(mailbox,data,mac) VALUES(?,?,?)')
          .run(item.mailbox, item.headRow.data, item.headRow.mac);
      }
      assertHeld(); database.exec('COMMIT');
    } catch (error) { try { database.exec('ROLLBACK'); } catch { /* Commit may already have settled. */ } throw error; }
    assertHeld();
    for (const item of items) heads.set(item.mailbox, { ...item.head, active: undefined });
  }
  return Object.freeze({
    mailboxIds: () => [...heads.keys()],
    restore(mailbox) { const head = readHead(mailbox); return head?.active ?? null; },
    async initialize(entries) {
      requireCondition(fresh && heads.size === 0, 'CHECKPOINT_CONFLICT');
      await admit();
      const prepared = entries.map(({ mailbox, active, history, receipts = [] }) => prepare(mailbox, active, history, receipts));
      requireCondition(prepared.reduce((n, item) => n + preparedBytes(item), 0)
        <= STORAGE_LIMITS.transaction_bytes, 'CHECKPOINT_CAPACITY');
      commitPrepared(prepared);
      const parent = await open(directory, constants.O_RDONLY | constants.O_DIRECTORY);
      try { await parent.sync(); } finally { await parent.close(); }
    },
    admit,
    getReceipt(mailbox, operationKey) {
      assertHeld(); counts(mailbox, heads.get(mailbox));
      const row = database.prepare('SELECT data,mac FROM receipts WHERE mailbox=? AND operation_key=?').get(mailbox, operationKey);
      if (!row) return null;
      const saved = bound(unpack(row), mailbox, 'receipt');
      requireCondition(saved.operation_key === operationKey && saved.generation <= heads.get(mailbox).generation,
        'STORAGE_INTEGRITY');
      return saved.receipt;
    },
    persist(mailbox, active, history, receipt = null) {
      commitPrepared([prepare(mailbox, active, history, receipt === null ? [] : [receipt])]);
    },
    readHistory(mailbox, after = 0, limit = 8) {
      assertHeld();
      requireCondition(Number.isSafeInteger(after) && after >= 0 && Number.isSafeInteger(limit) && limit >= 1 && limit <= 16);
      const head = heads.get(mailbox);
      requireCondition(head !== undefined, 'MAILBOX_NOT_FOUND');
      counts(mailbox, head);
      if (after >= head.generation) return [];
      function segmentAt(generation) {
        const row = database.prepare('SELECT data,mac FROM segments WHERE mailbox=? AND generation=?').get(mailbox, generation);
        const value = bound(unpack(row), mailbox, 'segment');
        requireCondition(value.generation === generation, 'STORAGE_INTEGRITY');
        return value;
      }
      let parent = after === 0 ? null : digest(segmentAt(after));
      const result = [];
      for (let generation = after + 1; generation <= Math.min(after + limit, head.generation); generation++) {
        const value = segmentAt(generation);
        requireCondition(value.parent === parent, 'STORAGE_INTEGRITY');
        result.push(value); parent = digest(value);
      }
      const last = result.at(-1).generation;
      requireCondition(last === head.generation ? parent === head.history_head
        : segmentAt(last + 1).parent === parent, 'STORAGE_INTEGRITY');
      return result;
    },
    async capacity(mailbox) {
      const current = await usage(directory), head = heads.get(mailbox);
      return { format: STORAGE_FORMAT, ...current, limits: STORAGE_LIMITS,
        generation: head.generation, operation_receipts: head.receipt_count,
        active_checkpoint_bytes: Buffer.byteLength(JSON.stringify(readHead(mailbox).active)) };
    },
    close() { database.close(); },
  });
}
