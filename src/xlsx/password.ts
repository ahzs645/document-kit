/** Protection passwords as Excel stores them: never the password, only a hash of it. */
import type { ProtectionPassword } from '../ream/core/spreadsheet-model'
import { sha512 } from '../ream/core/crypto/primitives'

/**
 * Excel's legacy 16-bit password hash (four hex digits), as `<sheetProtection password>` stores it. It deters, it
 * does not protect: anyone with the file can remove it. Every version of Excel accepts it.
 */
export function legacyPasswordHash(password: string): string {
  let hash = 0
  for (let i = password.length - 1; i >= 0; i--) {
    hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7fff)
    hash ^= password.charCodeAt(i)
  }
  hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7fff)
  hash ^= password.length
  hash ^= 0xce4b
  return hash.toString(16).toUpperCase()
}

function base64(bytes: Uint8Array): string {
  let s = ''
  for (const b of bytes) s += String.fromCharCode(b)
  return btoa(s)
}

/**
 * The SHA-512 hash Excel 2013 and later store (ISO/IEC 29500 §18.2.29): the salt and the UTF-16 password hashed,
 * then hashed again `spinCount` times with the round number. Give a `salt` (16 random bytes) to get the same hash
 * each time; without one a random salt is drawn. 100 000 rounds take a moment, as they are meant to.
 */
export function sha512Password(
  password: string,
  options: { readonly salt?: Uint8Array; readonly spinCount?: number } = {},
): ProtectionPassword {
  const salt = options.salt ?? crypto.getRandomValues(new Uint8Array(16))
  const spinCount = options.spinCount ?? 100_000
  const pw = new Uint8Array(password.length * 2)
  for (let i = 0; i < password.length; i++) {
    const c = password.charCodeAt(i)
    pw[i * 2] = c & 0xff
    pw[i * 2 + 1] = c >> 8
  }
  const first = new Uint8Array(salt.length + pw.length)
  first.set(salt)
  first.set(pw, salt.length)
  let hash = sha512(first)
  const buf = new Uint8Array(hash.length + 4)
  for (let i = 0; i < spinCount; i++) {
    buf.set(hash)
    buf[hash.length] = i & 0xff
    buf[hash.length + 1] = (i >>> 8) & 0xff
    buf[hash.length + 2] = (i >>> 16) & 0xff
    buf[hash.length + 3] = (i >>> 24) & 0xff
    hash = sha512(buf)
  }
  return { algorithmName: 'SHA-512', hashValue: base64(hash), saltValue: base64(salt), spinCount }
}
