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

/** Render the app (which starts on TinyIllustrativeFile.txt) and wait for the main window. */
export async function renderApp(): Promise<AppDownloads> {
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
  await expect.element(page.getByText('OTSoft 2.7 - TinyIllustrativeFile.txt')).toBeVisible()
  return { downloads, blobDownloads }
}

/** Open a file from disk with File ▸ Open, and wait for the main window to switch to it. */
export async function loadFile(filePath: string) {
  await page.getByTestId('file-input').upload(filePath)
  const name = filePath.split('/').pop()!
  await expect.element(page.getByText(`OTSoft 2.7 - ${name}`)).toBeVisible()
}

/**
 * Choose a menu item, e.g. `chooseMenu('View', 'View result in OTSoft')` or, in a submenu,
 * `chooseMenu('Options', 'Multiple runs', '10 runs')`. Captions are without `&`.
 */
export async function chooseMenu(...path: string[]) {
  const [top, ...items] = path
  await page.getByRole('menuitem', { name: top, exact: true }).last().click()
  for (const item of items) {
    await page
      .getByRole('menu')
      .getByRole('menuitem', { name: item, exact: true })
      .or(page.getByRole('menu').getByRole('menuitemcheckbox', { name: item, exact: true }))
      .last()
      .click()
  }
}

/** Answer the message box showing `text` (a substring) with `button`. */
export async function answerMsgBox(text: string | RegExp, button = 'OK') {
  const box = page.getByTestId('msgbox')
  await expect.poll(() => box.element().querySelector('.msgbox-text')?.textContent).toMatch(text)
  await box.getByRole('button', { name: button, exact: true }).click()
}

/** Click View Results and wait for the internal viewer. */
export async function viewResults() {
  await page.getByRole('button', { name: 'View Results' }).click()
  await expect.element(page.getByTestId('results-viewer')).toBeVisible()
}

/** The text of the file shown in the internal viewer. */
export function viewerText(): string {
  return page.getByTestId('results-viewer').element().querySelector('pre')?.textContent ?? ''
}

/** Strip the date/time stamp and run time from formatter output so snapshots are stable. */
export function normalizeOutput(content: string): string {
  return content
    .replace(/\d+-\d+-\d+, \d+:\d+ [ap]\.m\./g, '<TIMESTAMP>')
    .replace(/(Learning time:\s+)[\d.]+/g, '$1<TIME>')
}

/** Pick a framework on the main window, e.g. `selectFramework('Classical OT')`. */
export async function selectFramework(caption: string) {
  await page.getByRole('radio', { name: caption, exact: true }).click()
}

/** Click the main window's Rank button, whatever its caption says now. */
export async function clickRank() {
  await page.getByRole('button', { name: /^(Rank|Compute) / }).click()
}

/** Wait for the main window's progress box to say the run finished. */
export async function waitForDone() {
  await expect.element(page.getByTestId('progress-window')).toHaveTextContent("I'm done.")
}

/** Rank the current file with Classical OT and wait for it to finish. */
export async function rankClassical() {
  await selectFramework('Classical OT')
  await clickRank()
  await waitForDone()
}

/** In the results viewer, click "Download <file>" and return the captured download. */
export async function downloadShownFile(
  downloads: CapturedDownload[],
  fileName: string,
): Promise<CapturedDownload> {
  const before = downloads.length
  await page.getByRole('button', { name: `Download ${fileName}`, exact: true }).click()
  await expect.poll(() => downloads.length).toBe(before + 1)
  return downloads[before]
}

/** The files of a store-only ZIP (as `ZipBuilder` writes), as path → bytes. */
export function unzipStored(bytes: Uint8Array): Map<string, Uint8Array> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const files = new Map<string, Uint8Array>()
  let offset = 0
  while (offset + 30 <= bytes.length && view.getUint32(offset, true) === 0x04034b50) {
    const size = view.getUint32(offset + 18, true)
    const nameLength = view.getUint16(offset + 26, true)
    const extraLength = view.getUint16(offset + 28, true)
    const nameStart = offset + 30
    const name = new TextDecoder().decode(bytes.subarray(nameStart, nameStart + nameLength))
    const dataStart = nameStart + nameLength + extraLength
    files.set(name, bytes.subarray(dataStart, dataStart + size))
    offset = dataStart + size
  }
  return files
}

/** Download the whole `FilesFor<name>` folder from the results viewer, unzipped. */
export async function downloadFolder(
  downloads: CapturedDownload[],
  folder: string,
): Promise<Map<string, string>> {
  const before = downloads.length
  await page.getByRole('button', { name: `Download ${folder} (.zip)`, exact: true }).click()
  await expect.poll(() => downloads.length).toBe(before + 1)
  expect(downloads[before].filename).toBe(`${folder}.zip`)
  const entries = unzipStored(downloads[before].bytes)
  return new Map([...entries].map(([path, data]) => [path, decodeDownload(data)]))
}
