/**
 * Worker-side helpers that turn WASM objects into plain data and back.
 *
 * WASM objects created here never outlive the call that made them: each is freed before the
 * call returns (the parsed-tableau cache below is the one deliberate exception).
 */
import type { Tableau } from '../../pkg/ot_soft.js'
import * as wasm from '../../pkg/ot_soft.js'
import type { OptionsInit, TableauData } from './types.ts'

interface Freeable {
  free(): void
}

/** Build a WASM options object from plain fields, use it, and free it. */
export function withOptions<O extends Freeable, R>(
  Options: new () => O,
  init: OptionsInit<O>,
  body: (opts: O) => R,
): R {
  const opts = new Options()
  try {
    for (const [key, value] of Object.entries(init)) {
      // Structured clone keeps `undefined` fields; leave those at the Rust default.
      if (value !== undefined) (opts as Record<string, unknown>)[key] = value
    }
    return body(opts)
  } finally {
    opts.free()
  }
}

/** Every readable field of a freshly constructed WASM options object (the Rust defaults). */
export function readDefaults<O extends Freeable>(Options: new () => O): OptionsInit<O> {
  const opts = new Options()
  try {
    const values: Record<string, unknown> = {}
    for (const [key, descriptor] of Object.entries(
      Object.getOwnPropertyDescriptors(Options.prototype),
    )) {
      if (descriptor.get) values[key] = descriptor.get.call(opts)
    }
    return values as OptionsInit<O>
  } finally {
    opts.free()
  }
}

/** Copy a Rust tableau into plain data. */
export function toTableauData(tableau: Tableau): TableauData {
  const constraints = Array.from({ length: tableau.constraint_count() }, (_, i) => {
    const c = tableau.get_constraint(i)!
    try {
      return { abbrev: c.abbrev, fullName: c.full_name }
    } finally {
      c.free()
    }
  })
  const forms = Array.from({ length: tableau.form_count() }, (_, fi) => {
    const form = tableau.get_form(fi)!
    try {
      const candidates = Array.from({ length: form.candidate_count() }, (_, ci) => {
        const cand = form.get_candidate(ci)!
        try {
          return {
            form: cand.form,
            frequency: cand.frequency,
            violations: constraints.map((_, k) => cand.get_violation(k) ?? 0),
          }
        } finally {
          cand.free()
        }
      })
      return { input: form.input, candidates }
    } finally {
      form.free()
    }
  })
  return { constraints, forms }
}

/** Parse a tableau into plain data, freeing the Rust object. */
export function parseTableauData(text: string): TableauData {
  const tableau = wasm.parse_tableau(text)
  try {
    return toTableauData(tableau)
  } finally {
    tableau.free()
  }
}

// Panels pass the tableau text with every call, and most calls are for the loaded tableau, so
// the worker keeps the last parse instead of re-parsing for each result extraction.
let cached: { text: string; tableau: Tableau; data: TableauData } | null = null

/** The parsed tableau for `text`, as a Rust object (owned by the cache: do not free) and as data. */
export function cachedTableau(text: string): { tableau: Tableau; data: TableauData } {
  if (cached?.text !== text) {
    const tableau = wasm.parse_tableau(text)
    cached?.tableau.free()
    cached = { text, tableau, data: toTableauData(tableau) }
  }
  return cached
}
