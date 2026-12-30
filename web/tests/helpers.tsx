import { expect } from 'vitest'
import { page } from 'vitest/browser'
import { render } from 'vitest-browser-react'

import App from '../src/App'
import { BlobDownloadProvider } from '../src/contexts/blobDownloadContext'
import { DownloadProvider } from '../src/contexts/downloadContext'

export interface CapturedDownload {
  /** The downloaded bytes, decoded back to text (UTF-8 BOM stripped, else Windows-1252). */
  content: string
  /** The downloaded bytes as saved. */
  bytes: Uint8Array
  filename: string
}

export interface CapturedBlobDownload {
  blob: Blob
  filename: string
}

export interface AppDownloads {
  downloads: CapturedDownload[]
  blobDownloads: CapturedBlobDownload[]
}

const UTF8_BOM = [0xef, 0xbb, 0xbf]

/**
 * Decode downloaded bytes back to text, synchronously (the engine's decoder is async). Downloads
 * are UTF-8 with a BOM or ASCII-only (UTF-8 input), else Windows-1252 (see Rust `encode_output`).
 */
function decodeDownload(bytes: Uint8Array): string {
  const isUtf8 = UTF8_BOM.every((b, i) => bytes[i] === b)
  return new TextDecoder(isUtf8 ? 'utf-8' : 'windows-1252').decode(bytes)
}

export function renderApp(): AppDownloads {
  localStorage.clear()
  const downloads: CapturedDownload[] = []
  const blobDownloads: CapturedBlobDownload[] = []
  render(
    <DownloadProvider
      value={(bytes, filename) =>
        downloads.push({ content: decodeDownload(bytes), bytes, filename })
      }
    >
      <BlobDownloadProvider value={(blob, filename) => blobDownloads.push({ blob, filename })}>
        <App />
      </BlobDownloadProvider>
    </DownloadProvider>,
  )
  return { downloads, blobDownloads }
}

export async function loadExample() {
  await expect.element(page.getByText('Load Example Tableau')).toBeVisible()
  await page.getByText('Load Example Tableau').click()
  await expect.element(page.getByText('Tableau Analysis')).toBeVisible()
}

export async function loadFile(filePath: string) {
  await expect.element(page.getByTestId('file-input')).toBeInTheDocument()
  await page.getByTestId('file-input').upload(filePath)
  await expect.element(page.getByText('Tableau Analysis')).toBeVisible()
}

/** Open the Download menu in the action bar and click a specific item. */
export async function clickDownload(label: string) {
  const actionBar = page.getByTestId('action-bar')
  await actionBar.getByRole('button', { name: 'Download', exact: true }).click()
  await page.getByRole('menuitem', { name: label }).click()
}

/** Open the Download menu in the Hasse diagram section and click a specific item. */
export async function clickHasseDownload(label: string) {
  const hasse = page.getByTestId('hasse-diagram')
  await hasse.getByRole('button', { name: 'Download' }).click()
  await page.getByRole('menuitem', { name: label }).click()
}

/** Strip the date/time stamp from formatter output so snapshots are stable. */
export function normalizeOutput(content: string): string {
  return content.replace(/\d+-\d+-\d+, \d+:\d+ [ap]\.m\./g, '<TIMESTAMP>')
}
