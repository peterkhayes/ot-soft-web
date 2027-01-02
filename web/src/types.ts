/**
 * Encoding of an input file, as reported by Rust `decode_input_bytes` and accepted by
 * `encode_output`. Downloads mirror it.
 */
export type InputEncoding = 'windows-1252' | 'utf-8' | 'utf-8-bom'

/** Classical OT ranking algorithms (VB6 Constraint Demotion variants). */
export type ClassicalAlgorithm = 'rcd' | 'bcd' | 'bcd-specific' | 'lfcd'
