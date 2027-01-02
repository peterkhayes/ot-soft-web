/**
 * A Windows-style menu bar, mirroring VB6 `Begin VB.Menu` trees.
 *
 * Items follow VB6's model: every item has a caption (with an `&` access key), and may be
 * checked, disabled, hidden, or hold a submenu. A caption of `'-'` is a separator.
 *
 * Keyboard: Alt+letter opens a top-level menu (only in the topmost window), arrows move,
 * Enter/Space choose, a letter chooses the item with that access key, Escape closes.
 */
import { useCallback, useEffect, useId, useLayoutEffect, useRef, useState } from 'react'

import { Caption, parseCaption } from './caption.tsx'

export interface MenuItem {
  /** VB6 caption; `'-'` makes a separator. */
  caption: string
  onClick?: () => void
  /** `undefined`: not a checkable item. */
  checked?: boolean
  /** Default true. */
  enabled?: boolean
  /** Default true. */
  visible?: boolean
  /** A submenu. */
  items?: MenuItem[]
  /** Hover text. */
  title?: string
}

/** A top-level menu: a dropdown, or (with `onClick` and no items) a command on the bar itself. */
export type Menu = MenuItem

export const SEPARATOR: MenuItem = { caption: '-' }

/** Hover text of a VB6 menu item the port has not implemented yet. */
export const NOT_YET_AVAILABLE = 'Not yet available in the web version'

/**
 * A VB6 menu item the port has not implemented yet: shown greyed out, with a hover note.
 * (Items with no meaning in a browser are left out instead; see web/CLAUDE.md.)
 */
export const notYetAvailable = (caption: string): MenuItem => ({
  caption,
  enabled: false,
  title: NOT_YET_AVAILABLE,
})

const isSeparator = (item: MenuItem) => item.caption === '-'
const isVisible = (item: MenuItem) => item.visible !== false
const isEnabled = (item: MenuItem) => item.enabled !== false
const isFocusable = (item: MenuItem) => isVisible(item) && !isSeparator(item) && isEnabled(item)

/** Visible items, with separators collapsed the way Windows shows them (no leading/trailing/double). */
function shownItems(items: MenuItem[]): MenuItem[] {
  const visible = items.filter(isVisible)
  return visible.filter((item, i) => {
    if (!isSeparator(item)) return true
    const prev = visible[i - 1]
    return i > 0 && i < visible.length - 1 && prev !== undefined && !isSeparator(prev)
  })
}

/** Whether the element is in the topmost modal window (or no modal window is open). */
function isInTopWindow(el: HTMLElement): boolean {
  const modals = Array.from(document.querySelectorAll('dialog')).filter((d) => d.matches(':modal'))
  const top = modals[modals.length - 1]
  return top ? top.contains(el) : true
}

interface MenuBarProps {
  menus: Menu[]
  /** Accessible name of the bar. */
  label?: string
}

export function MenuBar({ menus, label = 'Menu bar' }: MenuBarProps) {
  const shown = menus.filter(isVisible)
  const [openIndex, setOpenIndex] = useState<number | null>(null)
  /** Whether the open menu should focus its first item (keyboard) or stay unfocused (mouse). */
  const [focusFirst, setFocusFirst] = useState(false)
  const barRef = useRef<HTMLDivElement>(null)
  const buttonRefs = useRef<(HTMLButtonElement | null)[]>([])

  const close = useCallback((refocus = false) => {
    setOpenIndex((index) => {
      if (refocus && index !== null) buttonRefs.current[index]?.focus()
      return null
    })
  }, [])

  const activateTop = useCallback(
    (index: number, viaKeyboard: boolean) => {
      const menu = shown[index]
      if (!menu || !isEnabled(menu)) return
      if (menu.items) {
        setFocusFirst(viaKeyboard)
        setOpenIndex(index)
        buttonRefs.current[index]?.focus()
      } else {
        setOpenIndex(null)
        menu.onClick?.()
      }
    },
    [shown],
  )

  // Close when clicking elsewhere.
  useEffect(() => {
    if (openIndex === null) return
    function onPointerDown(e: PointerEvent) {
      if (!barRef.current?.contains(e.target as Node)) setOpenIndex(null)
    }
    document.addEventListener('pointerdown', onPointerDown)
    return () => document.removeEventListener('pointerdown', onPointerDown)
  }, [openIndex])

  // Alt+letter opens the menu with that access key.
  useEffect(() => {
    function onKeyDown(e: KeyboardEvent) {
      if (!e.altKey || e.ctrlKey || e.metaKey || !barRef.current) return
      if (!isInTopWindow(barRef.current)) return
      const letter = /^Key([A-Z])$/.exec(e.code)?.[1]?.toLowerCase()
      if (!letter) return
      const index = shown.findIndex(
        (m) => isEnabled(m) && parseCaption(m.caption).accessKey === letter,
      )
      if (index < 0) return
      e.preventDefault()
      activateTop(index, true)
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [shown, activateTop])

  function onBarKeyDown(e: React.KeyboardEvent, index: number) {
    const step = (delta: number) => (index + delta + shown.length) % shown.length
    switch (e.key) {
      case 'ArrowRight':
        e.preventDefault()
        if (openIndex !== null) activateTop(step(1), true)
        else buttonRefs.current[step(1)]?.focus()
        break
      case 'ArrowLeft':
        e.preventDefault()
        if (openIndex !== null) activateTop(step(-1), true)
        else buttonRefs.current[step(-1)]?.focus()
        break
      case 'ArrowDown':
        if (shown[index]?.items) {
          e.preventDefault()
          activateTop(index, true)
        }
        break
      case 'Escape':
        if (openIndex !== null) {
          e.preventDefault()
          e.stopPropagation()
          close(true)
        }
        break
    }
  }

  return (
    <div className="menu-bar" role="menubar" aria-label={label} ref={barRef}>
      {shown.map((menu, index) => {
        const open = openIndex === index
        return (
          <div className="menu-bar-entry" key={menu.caption}>
            <button
              type="button"
              role="menuitem"
              ref={(el) => {
                buttonRefs.current[index] = el
              }}
              className={`menu-bar-item${open ? ' menu-bar-item--open' : ''}`}
              aria-haspopup={menu.items ? 'menu' : undefined}
              aria-expanded={menu.items ? open : undefined}
              aria-disabled={!isEnabled(menu) || undefined}
              title={menu.title}
              tabIndex={index === 0 ? 0 : -1}
              onClick={() => (open ? close() : activateTop(index, false))}
              onPointerEnter={() => {
                if (openIndex !== null && openIndex !== index && menu.items) {
                  setFocusFirst(false)
                  setOpenIndex(index)
                }
              }}
              onKeyDown={(e) => onBarKeyDown(e, index)}
            >
              <Caption caption={menu.caption} />
            </button>
            {open && menu.items && (
              <MenuPopup
                items={menu.items}
                focusFirst={focusFirst}
                onChoose={(item) => {
                  close(true)
                  item.onClick?.()
                }}
                onClose={() => close(true)}
                onNavigate={(delta) =>
                  activateTop((index + delta + shown.length) % shown.length, true)
                }
                label={parseCaption(menu.caption).text}
              />
            )}
          </div>
        )
      })}
    </div>
  )
}

interface MenuPopupProps {
  items: MenuItem[]
  focusFirst: boolean
  onChoose: (item: MenuItem) => void
  /** Close this popup (Escape, or ArrowLeft in a submenu). */
  onClose: () => void
  /** Move to the neighbouring top-level menu (top-level popups only). */
  onNavigate?: (delta: number) => void
  label: string
  submenu?: boolean
}

function MenuPopup({
  items,
  focusFirst,
  onChoose,
  onClose,
  onNavigate,
  label,
  submenu,
}: MenuPopupProps) {
  const visible = shownItems(items)
  const itemRefs = useRef<(HTMLElement | null)[]>([])
  const popupRef = useRef<HTMLDivElement>(null)
  const [openSub, setOpenSub] = useState<number | null>(null)
  const [subFocusFirst, setSubFocusFirst] = useState(false)
  const id = useId()

  const focusable = visible.map((item, i) => (isFocusable(item) ? i : -1)).filter((i) => i >= 0)

  useEffect(() => {
    if (focusFirst && focusable.length > 0) itemRefs.current[focusable[0]]?.focus()
    // Focus only when the popup opens.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  // Keep the popup inside the viewport.
  useLayoutEffect(() => {
    const el = popupRef.current
    if (!el) return
    const rect = el.getBoundingClientRect()
    const overflow = rect.right - window.innerWidth
    if (overflow > 0) el.style.transform = `translateX(${-Math.min(overflow + 4, rect.left)}px)`
  }, [])

  function move(from: number, delta: number) {
    if (focusable.length === 0) return
    const pos = focusable.indexOf(from)
    const next =
      pos < 0
        ? focusable[delta > 0 ? 0 : focusable.length - 1]
        : focusable[(pos + delta + focusable.length) % focusable.length]
    itemRefs.current[next]?.focus()
  }

  function choose(item: MenuItem, index: number, viaKeyboard: boolean) {
    if (!isEnabled(item)) return
    if (item.items) {
      setSubFocusFirst(viaKeyboard)
      setOpenSub(index)
    } else {
      onChoose(item)
    }
  }

  function onKeyDown(e: React.KeyboardEvent, index: number) {
    const item = visible[index]
    switch (e.key) {
      case 'ArrowDown':
        e.preventDefault()
        move(index, 1)
        return
      case 'ArrowUp':
        e.preventDefault()
        move(index, -1)
        return
      case 'Home':
        e.preventDefault()
        itemRefs.current[focusable[0]]?.focus()
        return
      case 'End':
        e.preventDefault()
        itemRefs.current[focusable[focusable.length - 1]]?.focus()
        return
      case 'Enter':
      case ' ':
        e.preventDefault()
        choose(item, index, true)
        return
      case 'ArrowRight':
        e.preventDefault()
        if (item.items && isEnabled(item)) choose(item, index, true)
        else onNavigate?.(1)
        return
      case 'ArrowLeft':
        e.preventDefault()
        if (submenu) onClose()
        else onNavigate?.(-1)
        return
      case 'Escape':
        e.preventDefault()
        e.stopPropagation()
        onClose()
        return
      case 'Tab':
        e.preventDefault()
        return
    }
    if (e.key.length === 1 && !e.altKey && !e.ctrlKey && !e.metaKey) {
      const letter = e.key.toLowerCase()
      const match = visible.findIndex(
        (it) => isFocusable(it) && parseCaption(it.caption).accessKey === letter,
      )
      if (match >= 0) {
        e.preventDefault()
        choose(visible[match], match, true)
      }
    }
  }

  return (
    <div
      className={`menu-popup${submenu ? ' menu-popup--sub' : ''}`}
      role="menu"
      aria-label={label}
      ref={popupRef}
      id={id}
    >
      {visible.map((item, index) => {
        if (isSeparator(item)) {
          return <div key={`sep-${index}`} role="separator" className="menu-separator" />
        }
        const enabled = isEnabled(item)
        const checkable = item.checked !== undefined
        return (
          <div className="menu-item-entry" key={`${item.caption}-${index}`}>
            <div
              role={checkable ? 'menuitemcheckbox' : 'menuitem'}
              aria-checked={checkable ? item.checked : undefined}
              aria-disabled={!enabled || undefined}
              title={item.title}
              aria-haspopup={item.items ? 'menu' : undefined}
              aria-expanded={item.items ? openSub === index : undefined}
              tabIndex={-1}
              ref={(el) => {
                itemRefs.current[index] = el
              }}
              className={`menu-item${enabled ? '' : ' menu-item--disabled'}`}
              onClick={() => choose(item, index, false)}
              onPointerEnter={(e) => {
                if (enabled) (e.currentTarget as HTMLElement).focus()
                if (item.items && enabled) {
                  setSubFocusFirst(false)
                  setOpenSub(index)
                } else {
                  setOpenSub(null)
                }
              }}
              onKeyDown={(e) => onKeyDown(e, index)}
            >
              <span className="menu-item-check" aria-hidden="true">
                {item.checked ? '✓' : ''}
              </span>
              <span className="menu-item-caption">
                <Caption caption={item.caption} />
              </span>
              <span className="menu-item-arrow" aria-hidden="true">
                {item.items ? '▸' : ''}
              </span>
            </div>
            {openSub === index && item.items && (
              <MenuPopup
                items={item.items}
                focusFirst={subFocusFirst}
                onChoose={onChoose}
                onClose={() => {
                  setOpenSub(null)
                  itemRefs.current[index]?.focus()
                }}
                label={parseCaption(item.caption).text}
                submenu
              />
            )}
          </div>
        )
      })}
    </div>
  )
}
