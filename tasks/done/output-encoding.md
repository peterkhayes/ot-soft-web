---
status: done
type: bug
priority: medium
depends_on: []
---

# Download encoding mirrors the input file's encoding

## Problem

Downloads are UTF-8 without a BOM (`web/src/utils.ts`). VB6 writes ANSI (Windows-1252), which Excel assumes for BOM-less files, so our non-ASCII output garbles in Excel (`é` → `Ã©`). See CLAUDE.md "Output equivalence".

## Decision (agreed with user, Dec 2026)

- **Mirror the input encoding.** Windows-1252 input → Windows-1252 output (no re-encoding of user text, byte-compatible with VB6). UTF-8 input → UTF-8 output.
- **BOM only when needed.** UTF-8 output gets a BOM only if it contains non-ASCII (Excel needs it; R's `read.delim` keeps a BOM in the first column name unless `fileEncoding = "UTF-8-BOM"`, so ASCII files stay BOM-less and byte-identical to VB6). Mention the R option in the help/download text.
- **Typed/pasted text and the built-in example** have no source encoding: treat as UTF-8.
- **No platform sniffing.** Bytes depend only on the input, never on the downloader's OS.
- **Unencodable characters** in Windows-1252 output are a Rust bug, not user error (all Rust-generated report characters, e.g. `¦`, are in 1252): fail loudly (debug assert / `OtError`), never substitute `?`.
- Applies to every download: text reports, HTML, and machine-read files (FTSum, CompactSum, TOrder, Sorted, HowIRanked, history files).

## Implementation

- `vb6::text`: decode returns the detected encoding (`Windows1252` | `Utf8 { bom }`) with the text; add an encoder `encode_output(text, encoding) -> Result<Vec<u8>, OtError>` applying the rules above. Encoding logic lives in Rust.
- Wasm: `decode_input_bytes` (used by `InputPanel.tsx`, `TextFileEditor.tsx`) also reports the encoding; web keeps it with the loaded tableau and passes it back when saving. `utils.ts` download takes bytes (`Uint8Array`) instead of a string.
- HTML: when 1252, declare `charset=windows-1252` in the `<meta>` (check what VB6 writes), else `utf-8`.
- Line endings stay LF (rule: identical to a human, parse identically in Excel/R).

## Acceptance Criteria

- [x] Rust unit tests: 1252 round trip (input bytes → output bytes, non-ASCII preserved); UTF-8 ASCII-only output has no BOM; UTF-8 non-ASCII output has a BOM; unencodable char fails.
- [x] Conformance: Windows-1252 cases compare encoded bytes (CRLF→LF only), not just decoded text.
- [x] Web test: uploading a 1252 file and downloading a report yields 1252 bytes.

## Notes

- Conformance inputs are ASCII (detected as UTF-8), so the byte check encodes Rust output as Windows-1252 and compares to the VB6 golden bytes (strict cases only).
- VB6 HTML declares no charset; Rust HTML declares one via `HTML_META_CHARSET_UTF8`, rewritten by `encode_html_output`.
