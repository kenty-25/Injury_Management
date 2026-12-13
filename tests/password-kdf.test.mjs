import assert from 'node:assert/strict';
import fs from 'node:fs';
import test from 'node:test';
import vm from 'node:vm';

const context = { Uint8Array };
vm.runInNewContext(fs.readFileSync('PasswordKdf.gs', 'utf8'), context);

const toBytes = value => new context.Uint8Array(Buffer.from(value, 'utf8'));

test('matches the PBKDF2-HMAC-SHA256 one-iteration test vector', () => {
  const result = context.PasswordKdf.derivePasswordKey(
    toBytes('password'),
    toBytes('salt'),
    1
  );
  assert.equal(
    Array.from(result, value => value.toString(16).padStart(2, '0')).join(''),
    '120fb6cffcf8b32c43e7225256c4f837a86548c92ccc35480805987cb70be17b'
  );
});

test('matches the PBKDF2-HMAC-SHA256 two-iteration test vector', () => {
  const result = context.PasswordKdf.derivePasswordKey(
    toBytes('password'),
    toBytes('salt'),
    2
  );
  assert.equal(
    Array.from(result, value => value.toString(16).padStart(2, '0')).join(''),
    'ae4d0c95af6b46d32d0adff928f06dd02a303f8ef3c251dfd6e2d85a95474c43'
  );
});

test('rejects invalid iteration counts instead of weakening the password hash', () => {
  assert.throws(() => context.PasswordKdf.derivePasswordKey(
    toBytes('password'),
    toBytes('salt'),
    0
  ));
});
