/**
 * VB6 conversions between text-box text and numbers, for the forms' text boxes. They mirror
 * `rust/src/vb6/num.rs` (`val`, `str_single`/`str_double`, `clng`), which the engine uses.
 */

/** Characters VB6 `Val` ignores anywhere inside a number. */
const VAL_IGNORED = /[ \t\r\n]/g

/**
 * VB6 `Val`: the longest numeric prefix of `text`, or 0 if there is none. Spaces, tabs and line
 * breaks are ignored everywhere (`Val("1 2") = 12`); `&H`/`&O` prefixes read hex and octal.
 */
export function vbVal(text: string): number {
  const s = text.replace(VAL_IGNORED, '')
  if (s.startsWith('&')) return valRadix(s.slice(1))
  const match = /^[+-]?(\d*)(?:\.(\d*))?/.exec(s)
  const mantissa = match?.[0] ?? ''
  if (!match || (match[1] ?? '') + (match[2] ?? '') === '') return 0
  const exponent = /^[eEdD]([+-]?\d+)/.exec(s.slice(mantissa.length))
  const value = Number(`${mantissa}${exponent ? `e${exponent[1]}` : ''}`)
  return Number.isFinite(value) ? value : 0
}

/** The part of a `Val` string after `&`: `H` hex, `O` or bare digits octal, wrapped like VB6. */
function valRadix(rest: string): number {
  const hex = /^[hH]/.test(rest)
  const radix = hex ? 16 : 8
  const body = /^[hHoO]/.test(rest) ? rest.slice(1) : rest
  const digits = (hex ? /^[0-9a-fA-F]*/ : /^[0-7]*/).exec(body)?.[0] ?? ''
  if (digits === '') return 0
  const value = parseInt(digits, radix)
  const [wrap16, wrap32] = hex ? [4, 8] : [6, 11]
  if (digits.length <= wrap16 && (hex || value <= 0xffff)) return (value << 16) >> 16
  if (digits.length <= wrap32) return value | 0
  return 0
}

const SIGNIFICANT_DIGITS = { single: 7, double: 15 } as const

/** A VB6 floating-point type. */
export type VbFloat = keyof typeof SIGNIFICANT_DIGITS

/** Round to VB6 `Single` precision. */
export const toSingle = (value: number): number => Math.fround(value)

/**
 * VB6 `Trim(Str(x))`: no leading zero below 1 (`.01`), and E-notation (`1E-08`) when the fixed
 * form would need more digits than the type shows.
 */
export function vbStr(value: number, type: VbFloat = 'double'): string {
  if (value === 0) return '0'
  const significant = SIGNIFICANT_DIGITS[type]
  const sign = value < 0 ? '-' : ''
  const [mantissa, exp] = Math.abs(value)
    .toExponential(significant - 1)
    .split('e')
  const exponent = Number(exp)
  const digits = mantissa.replace('.', '').replace(/0+$/, '')
  const fixed =
    exponent < 0 ? -exponent - 1 + digits.length <= significant : exponent <= significant - 1
  if (!fixed) {
    const rest = digits.slice(1)
    const expSign = exponent < 0 ? '-' : '+'
    return `${sign}${digits[0]}${rest ? `.${rest}` : ''}E${expSign}${String(Math.abs(exponent)).padStart(2, '0')}`
  }
  if (exponent < 0) return `${sign}.${'0'.repeat(-exponent - 1)}${digits}`
  const padded = digits.padEnd(exponent + 1, '0')
  const int = padded.slice(0, exponent + 1)
  const frac = padded.slice(exponent + 1)
  return `${sign}${int}${frac ? `.${frac}` : ''}`
}

const LONG_MIN = -2_147_483_648
const LONG_MAX = 2_147_483_647

/**
 * VB6 assignment of a number to a `Long` (`CLng`): rounds half to even. Returns null where VB6
 * stops with run-time error 6 (Overflow).
 */
export function vbLong(value: number): number | null {
  const floor = Math.floor(value)
  const diff = value - floor
  const rounded = diff > 0.5 || (diff === 0.5 && floor % 2 !== 0) ? floor + 1 : floor
  return rounded < LONG_MIN || rounded > LONG_MAX ? null : rounded
}

/** VB6's message for run-time error 6. */
export const OVERFLOW_MESSAGE = 'Run-time error 6: Overflow'
