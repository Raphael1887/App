import { createHash, createHmac, randomBytes, timingSafeEqual, createCipheriv, createDecipheriv } from 'node:crypto'

export function readEncryptionKey(value) {
  const key = Buffer.from(value ?? '', 'base64')
  if (key.length !== 32) {
    throw new Error('TOKEN_ENCRYPTION_KEY must be a base64-encoded 32-byte key.')
  }
  return key
}

export function encryptToken(value, key) {
  const iv = randomBytes(12)
  const cipher = createCipheriv('aes-256-gcm', key, iv)
  const ciphertext = Buffer.concat([cipher.update(value, 'utf8'), cipher.final()])
  return [iv, cipher.getAuthTag(), ciphertext].map((part) => part.toString('base64url')).join('.')
}

export function decryptToken(value, key) {
  const [iv, tag, ciphertext] = value.split('.').map((part) => Buffer.from(part, 'base64url'))
  if (!iv || !tag || !ciphertext || iv.length !== 12 || tag.length !== 16) {
    throw new Error('Stored token has an invalid encrypted format.')
  }
  const decipher = createDecipheriv('aes-256-gcm', key, iv)
  decipher.setAuthTag(tag)
  return Buffer.concat([decipher.update(ciphertext), decipher.final()]).toString('utf8')
}

export function createSessionCookie(secret, now = Date.now()) {
  const sessionId = randomBytes(32).toString('base64url')
  const expiresAt = now + 12 * 60 * 60 * 1000
  const payload = `${expiresAt}.${sessionId}`
  const signature = createHmac('sha256', secret).update(payload).digest('base64url')
  return { cookie: `${payload}.${signature}`, sessionId, expiresAt }
}

export function verifySessionCookie(value, secret, now = Date.now()) {
  const [expiresAtText, sessionId, signature, ...rest] = (value ?? '').split('.')
  if (!expiresAtText || !sessionId || !signature || rest.length > 0) return null
  const expiresAt = Number(expiresAtText)
  if (!Number.isSafeInteger(expiresAt) || expiresAt <= now) return null
  const payload = `${expiresAtText}.${sessionId}`
  const expected = createHmac('sha256', secret).update(payload).digest()
  const received = Buffer.from(signature, 'base64url')
  if (received.length !== expected.length || !timingSafeEqual(received, expected)) return null
  return sessionId
}

export function hashValue(value) {
  return createHash('sha256').update(value).digest('hex')
}

export function constantTimeEqual(left, right) {
  const leftHash = createHash('sha256').update(left).digest()
  const rightHash = createHash('sha256').update(right).digest()
  return timingSafeEqual(leftHash, rightHash)
}
