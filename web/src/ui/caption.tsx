/**
 * VB6 captions mark their access key with `&` (`"E&xit"` → Exit, with the x underlined);
 * `&&` is a literal ampersand.
 */

export interface ParsedCaption {
  /** The caption as displayed, without `&` markers. */
  text: string
  /** Index in `text` of the access key, or -1. */
  accessIndex: number
  /** The access key, lower-cased, or null. */
  accessKey: string | null
}

export function parseCaption(caption: string): ParsedCaption {
  let text = ''
  let accessIndex = -1
  for (let i = 0; i < caption.length; i++) {
    const ch = caption[i]
    if (ch === '&' && i + 1 < caption.length) {
      i++
      if (caption[i] !== '&' && accessIndex < 0) accessIndex = text.length
    }
    text += caption[i]
  }
  return {
    text,
    accessIndex,
    accessKey: accessIndex >= 0 ? text[accessIndex].toLowerCase() : null,
  }
}

/** The caption without its `&` markers. */
export function captionText(caption: string): string {
  return parseCaption(caption).text
}

/** Renders a VB6 caption with its access key underlined. */
export function Caption({ caption }: { caption: string }) {
  const { text, accessIndex } = parseCaption(caption)
  if (accessIndex < 0) return <>{text}</>
  return (
    <>
      {text.slice(0, accessIndex)}
      <u className="access-key">{text[accessIndex]}</u>
      {text.slice(accessIndex + 1)}
    </>
  )
}
