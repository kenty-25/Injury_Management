import { pbkdf2 } from '@noble/hashes/pbkdf2';
import { sha256 } from '@noble/hashes/sha2';

export function derivePasswordKey(passwordBytes, salt, iterations) {
  return pbkdf2(sha256, passwordBytes, salt, {
    c: iterations,
    dkLen: 32
  });
}
