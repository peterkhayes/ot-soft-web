// Reads a window's menu tree as text, in the format of the VB6 tour's menu dumps
// (conformance/automation/ui_tour.py `dump_menus`): one item per line, indented two spaces per
// level, `----` for separators, flags in brackets.
import { userEvent } from 'vitest/browser'

import { NOT_YET_AVAILABLE } from '../src/ui/MenuBar'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

/** The web-only flag of an item shown greyed out with the `NOT_YET_AVAILABLE` note. */
export const NOT_YET_AVAILABLE_FLAG = 'not yet available'

function flags(item: Element): string {
  const list = [
    item.getAttribute('aria-checked') === 'true' && 'checked',
    item.getAttribute('aria-disabled') === 'true' && 'disabled',
    item.getAttribute('title') === NOT_YET_AVAILABLE && NOT_YET_AVAILABLE_FLAG,
  ].filter(Boolean)
  return list.length ? `  [${list.join(', ')}]` : ''
}

async function readPopup(popup: Element, depth: number, lines: string[]) {
  for (const entry of Array.from(popup.children)) {
    if (entry.getAttribute('role') === 'separator') {
      lines.push('  '.repeat(depth) + '----')
      continue
    }
    const item = entry.querySelector('[role^="menuitem"]')!
    const caption = item.querySelector('.menu-item-caption')?.textContent ?? ''
    lines.push('  '.repeat(depth) + caption + flags(item))
    if (item.getAttribute('aria-haspopup') && item.getAttribute('aria-disabled') !== 'true') {
      await userEvent.hover(item)
      await sleep(100)
      const sub = entry.querySelector('[role="menu"]')
      if (sub) await readPopup(sub, depth + 1, lines)
    }
  }
}

/**
 * The menu tree of the menu bar in `container`. Opens each dropdown in turn (commands on the
 * bar itself, such as "Return to main menu", are listed but not clicked).
 */
export async function readMenus(container: Element): Promise<string> {
  const bar = container.querySelector('[role="menubar"]')
  if (!bar) throw new Error('No menu bar')
  const lines: string[] = []
  for (const top of Array.from(bar.querySelectorAll(':scope > * > [role="menuitem"]'))) {
    lines.push((top.textContent ?? '') + flags(top))
    if (!top.getAttribute('aria-haspopup')) continue
    await userEvent.click(top)
    const popup = top.parentElement!.querySelector('[role="menu"]')
    if (popup) await readPopup(popup, 1, lines)
    await userEvent.keyboard('{Escape}')
  }
  return lines.join('\n') + '\n'
}
