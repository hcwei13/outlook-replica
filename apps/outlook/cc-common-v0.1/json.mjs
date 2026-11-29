import { copyNativeBytes } from './data.mjs';

const utf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

// Scan decoded keys and depth before parsing the complete value. JSON.parse
// remains the grammar authority, including every escape and number token.
export function parseStrictJson(bytes, { maxBytes = 65536, maxDepth = 8 } = {}) {
  const source = utf8.decode(copyNativeBytes(bytes, { maxBytes }));
  let cursor = 0;
  function require(condition) {
    if (!condition) throw new TypeError('Invalid JSON.');
  }
  function whitespace() {
    while (cursor < source.length && /[ \t\r\n]/u.test(source[cursor])) cursor += 1;
  }
  function stringToken() {
    require(source[cursor] === '"');
    const start = cursor++;
    while (cursor < source.length) {
      const character = source[cursor++];
      if (character === '"') {
        const value = JSON.parse(source.slice(start, cursor));
        require(value.isWellFormed());
        return value;
      }
      if (character === '\\') cursor += 1;
    }
    throw new TypeError('Invalid JSON.');
  }
  function value(depth) {
    require(depth <= maxDepth);
    whitespace();
    const opening = source[cursor];
    if (opening === '"') { stringToken(); return; }
    if (opening === '{' || opening === '[') {
      const closing = opening === '{' ? '}' : ']';
      const keys = new Set();
      cursor += 1;
      whitespace();
      if (source[cursor] === closing) { cursor += 1; return; }
      while (true) {
        if (opening === '{') {
          whitespace();
          const key = stringToken();
          require(!keys.has(key));
          keys.add(key);
          whitespace();
          require(source[cursor++] === ':');
        }
        value(depth + 1);
        whitespace();
        if (source[cursor] === closing) { cursor += 1; return; }
        require(source[cursor++] === ',');
      }
    }
    const start = cursor;
    while (cursor < source.length && !/[,\]} \t\r\n]/u.test(source[cursor])) cursor += 1;
    require(cursor > start);
    const scalar = JSON.parse(source.slice(start, cursor));
    require(typeof scalar !== 'number' || Number.isFinite(scalar));
  }
  try {
    require(source[0] !== '\uFEFF');
    value(0);
    whitespace();
    require(cursor === source.length);
    return JSON.parse(source);
  } catch {
    throw new TypeError('Invalid JSON.');
  }
}
