import test from 'node:test'
import assert from 'node:assert/strict'
import { randomBytes } from 'node:crypto'
import {
  constantTimeEqual,
  createSessionCookie,
  decryptToken,
  encryptToken,
  readEncryptionKey,
  verifySessionCookie,
} from './security.js'

test('refresh tokens are encrypted and can only be decrypted with the same key', () => {
  const key = randomBytes(32)
  const encrypted = encryptToken('refresh-token-example', key)
  assert.notEqual(encrypted, 'refresh-token-example')
  assert.equal(decryptToken(encrypted, key), 'refresh-token-example')
  assert.throws(() => decryptToken(encrypted, randomBytes(32)))
})

test('session cookies are signed and expire after their fixed lifetime', () => {
  const now = 1_800_000_000_000
  const secret = 'a session secret with enough entropy for tests'
  const session = createSessionCookie(secret, now)
  assert.equal(verifySessionCookie(session.cookie, secret, now), session.sessionId)
  assert.equal(verifySessionCookie(`${session.cookie}x`, secret, now), null)
  assert.equal(verifySessionCookie(session.cookie, secret, session.expiresAt), null)
})

test('encryption configuration and secret comparisons are validated', () => {
  const key = randomBytes(32)
  assert.deepEqual(readEncryptionKey(key.toString('base64')), key)
  assert.throws(() => readEncryptionKey('not-a-32-byte-key'))
  assert.equal(constantTimeEqual('same secret', 'same secret'), true)
  assert.equal(constantTimeEqual('same secret', 'different secret'), false)
})
