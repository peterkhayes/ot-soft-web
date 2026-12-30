import { useEffect, useRef, useState } from 'react'

/** Content this much taller than the collapsed height is still shown whole. */
const OVERFLOW_TOLERANCE_PX = 100

const FORM_CONTROL_SELECTOR = 'input, select, textarea'

/** The collapsed height for the current viewport, defined in style.css. */
function collapsedMaxHeight(el: HTMLElement): number {
  return parseFloat(getComputedStyle(el).getPropertyValue('--collapsed-max-height'))
}

/**
 * Collapses tall content behind an Expand/Collapse toggle (only shown when the content overflows).
 * Using a form control inside expands the section, so the form's action buttons are never hidden.
 */
export default function ExpandableSection({ children }: { children: React.ReactNode }) {
  const [expanded, setExpanded] = useState(false)
  const [overflows, setOverflows] = useState(false)
  const bodyRef = useRef<HTMLDivElement>(null)

  useEffect(() => {
    const el = bodyRef.current
    if (!el) return
    const ro = new ResizeObserver(() => {
      setOverflows(el.scrollHeight > collapsedMaxHeight(el) + OVERFLOW_TOLERANCE_PX)
    })
    ro.observe(el)
    return () => ro.disconnect()
  }, [])

  // Expands even when nothing overflows yet: an option may reveal more controls and push the
  // action buttons past the threshold.
  function expandOnFormUse(event: React.SyntheticEvent) {
    if (event.target instanceof Element && event.target.matches(FORM_CONTROL_SELECTOR)) {
      setExpanded(true)
    }
  }

  return (
    <div className="expandable-section">
      <div
        ref={bodyRef}
        className={`expandable-body${!expanded ? ' expandable-body--collapsed' : ''}${overflows ? ' expandable-body--overflows' : ''}`}
        // Focus covers keyboard use; click covers the hidden radios, which never take focus.
        onFocus={expandOnFormUse}
        onClick={expandOnFormUse}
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
