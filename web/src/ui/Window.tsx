/**
 * Windows-style window chrome: a title bar, an optional menu bar, and a body.
 *
 * `WindowFrame` is the chrome alone (used for the main window, which is the page itself).
 * `Window` is a VB6 form opened over it: a modal `<dialog>` whose Escape key and title-bar
 * close button call `onClose` (omit `onClose` for forms that cannot be closed that way).
 */
import { type ReactNode, useEffect, useId, useRef } from 'react'
import { createPortal } from 'react-dom'

import { type Menu, MenuBar } from './MenuBar.tsx'

interface WindowFrameProps {
  title: string
  menus?: Menu[]
  onClose?: () => void
  children: ReactNode
  className?: string
  titleId?: string
}

export function WindowFrame({
  title,
  menus,
  onClose,
  children,
  className,
  titleId,
}: WindowFrameProps) {
  return (
    <div className={`window${className ? ` ${className}` : ''}`}>
      <div className="window-title-bar">
        <span className="window-title" id={titleId}>
          {title}
        </span>
        {onClose && (
          <button
            type="button"
            className="window-close"
            aria-label={`Close ${title}`}
            onClick={onClose}
          >
            ×
          </button>
        )}
      </div>
      {menus && menus.length > 0 && <MenuBar menus={menus} label={`${title} menu bar`} />}
      <div className="window-body">{children}</div>
    </div>
  )
}

interface WindowProps extends Omit<WindowFrameProps, 'titleId'> {
  /** Test id of the `<dialog>`. */
  testId?: string
}

/** A modal window (VB6 form shown over the main window). Rendered into `document.body`. */
export function Window({ testId, onClose, ...frame }: WindowProps) {
  const dialogRef = useRef<HTMLDialogElement>(null)
  const titleId = useId()
  const onCloseRef = useRef(onClose)
  useEffect(() => {
    onCloseRef.current = onClose
  })

  useEffect(() => {
    const dialog = dialogRef.current
    if (!dialog) return
    if (!dialog.open) dialog.showModal()
    function onCancel(e: Event) {
      e.preventDefault()
      onCloseRef.current?.()
    }
    dialog.addEventListener('cancel', onCancel)
    return () => {
      dialog.removeEventListener('cancel', onCancel)
      if (dialog.open) dialog.close()
    }
  }, [])

  return createPortal(
    <dialog
      ref={dialogRef}
      className="window-dialog"
      aria-labelledby={titleId}
      data-testid={testId}
    >
      <WindowFrame {...frame} onClose={onClose} titleId={titleId} />
    </dialog>,
    document.body,
  )
}
