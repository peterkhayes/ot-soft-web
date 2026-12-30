import { useEffect, useState } from 'react'

/**
 * The value of a quick engine call, recomputed whenever `load` changes (memoize it with
 * `useCallback`). `undefined` while loading, after a failure (logged), or when `load` is null.
 */
export function useEngineValue<T>(load: (() => Promise<T>) | null): T | undefined {
  const [loaded, setLoaded] = useState<{ load: () => Promise<T>; value: T } | null>(null)

  useEffect(() => {
    if (!load) return
    let current = true
    load().then(
      (value) => {
        if (current) setLoaded({ load, value })
      },
      (err: unknown) => console.warn('Engine call failed:', err),
    )
    return () => {
      current = false
    }
  }, [load])

  return loaded && loaded.load === load ? loaded.value : undefined
}
