/**
 * VB6 `OTSoftRecentlyOpenedFiles.txt`: the last files opened, most recent first. VB6 keeps
 * paths and reopens the file from disk; a browser cannot, so we keep each file's text.
 */
import { TINY_EXAMPLE } from '../constants.ts'
import { DEFAULT_INPUT_ENCODING } from '../contexts/inputEncodingContext.ts'
import type { InputEncoding } from '../types.ts'
import type { InputFile } from './inputFile.ts'

/** VB6 File ▸ Open recent has six items. */
export const RECENT_FILE_COUNT = 6

const STORAGE_KEY = 'otsoft:recent-files'

const ENCODINGS: ReadonlySet<InputEncoding> = new Set(['windows-1252', 'utf-8', 'utf-8-bom'])

/** The file OTSoft gives a first-time user (VB6 `GiveUserAFileToRun`). */
export const TINY_ILLUSTRATIVE_FILE: InputFile = {
  name: 'TinyIllustrativeFile.txt',
  text: TINY_EXAMPLE,
  encoding: DEFAULT_INPUT_ENCODING,
}

function isInputFile(value: unknown): value is InputFile {
  if (typeof value !== 'object' || value === null) return false
  const v = value as Record<string, unknown>
  return (
    typeof v.name === 'string' &&
    typeof v.text === 'string' &&
    ENCODINGS.has(v.encoding as InputEncoding)
  )
}

export function readRecentFiles(): InputFile[] {
  try {
    const parsed = JSON.parse(localStorage.getItem(STORAGE_KEY) ?? '[]') as unknown
    return Array.isArray(parsed) ? parsed.filter(isInputFile).slice(0, RECENT_FILE_COUNT) : []
  } catch {
    return []
  }
}

/** Put `file` first (replacing an older copy with the same name) and save. */
export function rememberRecentFile(recent: InputFile[], file: InputFile): InputFile[] {
  const next = [file, ...recent.filter((f) => f.name !== file.name)].slice(0, RECENT_FILE_COUNT)
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(next))
  } catch {
    // Quota exceeded: keep the list in memory only.
  }
  return next
}
