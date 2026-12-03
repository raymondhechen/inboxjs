/**
 * Byte and text helpers built on web globals (`atob`, `btoa`, `TextEncoder`,
 * `TextDecoder`), so the package runs anywhere `fetch` does: Node, Bun, Deno,
 * Cloudflare Workers and other edge runtimes.
 */

// `String.fromCharCode(...chunk)` spreads its argument list on the stack, so
// a large attachment is converted a slice at a time.
const BINARY_STRING_CHUNK_BYTES = 0x8000

const utf8Encoder = new TextEncoder()
const utf8Decoder = new TextDecoder()

export const utf8ToBytes = (text: string) => utf8Encoder.encode(text)

export const bytesToUtf8 = (bytes: Uint8Array) => utf8Decoder.decode(bytes)

export const bytesToBase64 = (bytes: Uint8Array) => {
  let binary = ''
  for (let start = 0; start < bytes.length; start += BINARY_STRING_CHUNK_BYTES) {
    binary += String.fromCharCode(
      ...bytes.subarray(start, start + BINARY_STRING_CHUNK_BYTES)
    )
  }
  return btoa(binary)
}

/** URL-safe base64 without padding, as Gmail's `raw` field expects. */
export const bytesToBase64Url = (bytes: Uint8Array) =>
  bytesToBase64(bytes)
    .replace(/\+/g, '-')
    .replace(/\//g, '_')
    .replace(/=+$/, '')

/**
 * Decodes standard or URL-safe base64, padded or not. Gmail sends bodies and
 * attachments URL-safe and unpadded; Pub/Sub sends standard base64.
 */
export const base64ToBytes = (data: string) => {
  const base64 = data.replace(/-/g, '+').replace(/_/g, '/').replace(/\s+/g, '')
  const padded = base64 + '='.repeat((4 - (base64.length % 4)) % 4)
  const binary = atob(padded)
  const bytes = new Uint8Array(binary.length)
  for (let index = 0; index < binary.length; index++) {
    bytes[index] = binary.charCodeAt(index)
  }
  return bytes
}

/**
 * Decodes bytes in the charset a message part declares. A charset the runtime
 * does not know falls back to UTF-8, which still reads ASCII correctly.
 */
export const decodeCharset = (bytes: Uint8Array, charset: string | null) => {
  if (charset) {
    try {
      return new TextDecoder(charset).decode(bytes)
    } catch {
      // Unknown label: fall through to UTF-8.
    }
  }
  return utf8Decoder.decode(bytes)
}
