/**
 * VB6 `MsgBox`, as an in-page modal window. `useMsgBox()` returns an async function: it shows
 * the message and resolves with the button the user chose. Messages queue if one is already up.
 */
import { createContext, type ReactNode, useCallback, useContext, useState } from 'react'

import { Window } from './Window.tsx'

export type MsgBoxButtons = 'ok' | 'okCancel' | 'yesNo' | 'yesNoCancel'
export type MsgBoxIcon = 'critical' | 'question' | 'exclamation' | 'information'
export type MsgBoxResult = 'ok' | 'cancel' | 'yes' | 'no'

export interface MsgBoxOptions {
  buttons?: MsgBoxButtons
  icon?: MsgBoxIcon
  /** Window title; VB6's default is the application title. */
  title?: string
}

export type MsgBoxFn = (prompt: string, options?: MsgBoxOptions) => Promise<MsgBoxResult>

/** VB6's default MsgBox title: the project's `Title`. */
export const APP_TITLE = 'OTSoft'

const BUTTONS: Record<MsgBoxButtons, { result: MsgBoxResult; caption: string }[]> = {
  ok: [{ result: 'ok', caption: 'OK' }],
  okCancel: [
    { result: 'ok', caption: 'OK' },
    { result: 'cancel', caption: 'Cancel' },
  ],
  yesNo: [
    { result: 'yes', caption: 'Yes' },
    { result: 'no', caption: 'No' },
  ],
  yesNoCancel: [
    { result: 'yes', caption: 'Yes' },
    { result: 'no', caption: 'No' },
    { result: 'cancel', caption: 'Cancel' },
  ],
}

/** What closing the window (Escape, ×) answers: Cancel if offered, else the only/last choice. */
function closeResult(buttons: MsgBoxButtons): MsgBoxResult {
  switch (buttons) {
    case 'ok':
      return 'ok'
    case 'okCancel':
    case 'yesNoCancel':
      return 'cancel'
    case 'yesNo':
      return 'no'
    default: {
      const unreachable: never = buttons
      return unreachable
    }
  }
}

const ICONS: Record<MsgBoxIcon, string> = {
  critical: '⛔',
  question: '❓',
  exclamation: '⚠️',
  information: 'ℹ️',
}

interface PendingMsgBox {
  id: number
  prompt: string
  options: MsgBoxOptions
  resolve: (result: MsgBoxResult) => void
}

let nextMsgBoxId = 1

const MsgBoxContext = createContext<MsgBoxFn | null>(null)

export function useMsgBox(): MsgBoxFn {
  const fn = useContext(MsgBoxContext)
  if (!fn) throw new Error('useMsgBox() needs a <MsgBoxProvider>')
  return fn
}

export function MsgBoxProvider({ children }: { children: ReactNode }) {
  const [queue, setQueue] = useState<PendingMsgBox[]>([])

  const msgBox = useCallback<MsgBoxFn>(
    (prompt, options = {}) =>
      new Promise((resolve) =>
        setQueue((q) => [...q, { id: nextMsgBoxId++, prompt, options, resolve }]),
      ),
    [],
  )

  const current = queue[0]
  function answer(result: MsgBoxResult) {
    current?.resolve(result)
    setQueue((q) => q.slice(1))
  }

  const buttons = current?.options.buttons ?? 'ok'
  return (
    <MsgBoxContext.Provider value={msgBox}>
      {children}
      {current && (
        <Window
          // A fresh window for each message, so focus lands on its first button.
          key={current.id}
          title={current.options.title ?? APP_TITLE}
          onClose={() => answer(closeResult(buttons))}
          className="msgbox"
          testId="msgbox"
        >
          <div className="msgbox-content">
            {current.options.icon && (
              <span className="msgbox-icon" aria-hidden="true">
                {ICONS[current.options.icon]}
              </span>
            )}
            <p className="msgbox-text">{current.prompt}</p>
          </div>
          <div className="msgbox-buttons">
            {BUTTONS[buttons].map((b, i) => (
              <button
                key={b.result}
                type="button"
                className="command-button"
                autoFocus={i === 0}
                onClick={() => answer(b.result)}
              >
                {b.caption}
              </button>
            ))}
          </div>
        </Window>
      )}
    </MsgBoxContext.Provider>
  )
}
