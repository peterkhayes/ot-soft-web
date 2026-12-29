import { useEffect, useRef, useState } from 'react'

const COLLAPSED_MAX_HEIGHT = 900
const COLLAPSED_MAX_HEIGHT_MOBILE = 1350
const MOBILE_BREAKPOINT = 768

/** Collapses tall content behind an Expand/Collapse toggle (only shown when the content overflows). */
export default function ExpandableSection({ children }: { children: React.ReactNode }) {
  const [expanded, setExpanded] = useState(false)
  const [overflows, setOverflows] = useState(false)
  const bodyRef = useRef<HTMLDivElement>(null)

  useEffect(() => {
    const el = bodyRef.current
    if (!el) return
    const ro = new ResizeObserver(() => {
      const maxHeight =
        window.innerWidth <= MOBILE_BREAKPOINT ? COLLAPSED_MAX_HEIGHT_MOBILE : COLLAPSED_MAX_HEIGHT
      setOverflows(el.scrollHeight > maxHeight + 100)
    })
    ro.observe(el)
    return () => ro.disconnect()
  }, [])

  return (
    <div className="expandable-section">
      <div
        ref={bodyRef}
        className={`expandable-body${!expanded ? ' expandable-body--collapsed' : ''}${overflows ? ' expandable-body--overflows' : ''}`}
      >
        {children}
      </div>
      {overflows && (
        <div className="expand-bar">
          <button className="expand-toggle" onClick={() => setExpanded((e) => !e)}>
            {expanded ? (
              <>
                <svg
                  width="14"
                  height="14"
                  viewBox="0 0 24 24"
                  fill="none"
                  stroke="currentColor"
                  strokeWidth="2.5"
                  aria-hidden="true"
                >
                  <polyline points="18 15 12 9 6 15" />
                </svg>
                Collapse
              </>
            ) : (
              <>
                <svg
                  width="14"
                  height="14"
                  viewBox="0 0 24 24"
                  fill="none"
                  stroke="currentColor"
                  strokeWidth="2.5"
                  aria-hidden="true"
                >
                  <polyline points="6 9 12 15 18 9" />
                </svg>
                Expand
              </>
            )}
          </button>
        </div>
      )}
    </div>
  )
}
