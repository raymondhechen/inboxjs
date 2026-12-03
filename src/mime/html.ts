import { convert } from 'html-to-text'

// html-to-text is linear, but a marketing email can be megabytes of HTML whose
// readable text sits up front. Capping the input keeps one pathological email
// from holding the event loop.
const MAX_INPUT_LENGTH = 256 * 1024

// html-to-text walks the DOM recursively: a body nested about 1,900 levels
// deep throws "Maximum call stack size exceeded". Unclosed tags nest everything
// after them, so real-world junk gets there. Whatever sits deeper than this
// becomes "...", well short of the stack limit; real email nests tens of levels.
const MAX_NESTING_DEPTH = 1000

const HEADINGS = ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']

/**
 * An email's HTML as readable plain text: no images, no line wrapping, and
 * headings in the sender's own casing (html-to-text uppercases them by
 * default). Link URLs are left out unless asked for.
 */
export const htmlToText = (
  html: string,
  { includeLinkUrls = false }: { includeLinkUrls?: boolean } = {}
) =>
  convert(html, {
    wordwrap: false,
    limits: {
      maxInputLength: MAX_INPUT_LENGTH,
      maxDepth: MAX_NESTING_DEPTH
    },
    selectors: [
      { selector: 'img', format: 'skip' },
      {
        selector: 'a',
        options: includeLinkUrls
          ? { hideLinkHrefIfSameAsText: true }
          : { ignoreHref: true }
      },
      ...HEADINGS.map((selector) => ({ selector, options: { uppercase: false } }))
    ]
  }).trim()

const NAMED_ENTITIES: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: ' '
}

/**
 * Decodes the HTML entities Gmail leaves in snippets (`&#39;`, `&amp;`), which
 * are otherwise shown to users verbatim.
 */
export const decodeHtmlEntities = (text: string) =>
  text.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (entity, body: string) => {
    if (body.startsWith('#')) {
      const codePoint = body[1]?.toLowerCase() === 'x'
        ? Number.parseInt(body.slice(2), 16)
        : Number.parseInt(body.slice(1), 10)
      return Number.isFinite(codePoint) && codePoint <= 0x10ffff
        ? String.fromCodePoint(codePoint)
        : entity
    }
    return NAMED_ENTITIES[body.toLowerCase()] ?? entity
  })
