import '../../style.css'

import { expect, test } from 'vitest'
import { page } from 'vitest/browser'
import { render } from 'vitest-browser-react'

import ExpandableSection from '../../src/components/ExpandableSection'
import { loadExample, renderApp } from '../helpers'

const VIEWPORTS = [
  { width: 1280, height: 800 },
  { width: 800, height: 900 },
  { width: 390, height: 800 },
]

/** Let the section's ResizeObserver report and React re-render. */
const settle = () => new Promise((resolve) => setTimeout(resolve, 200))

const toggle = (name: 'Expand' | 'Collapse') => page.getByRole('button', { name, exact: true })

test.each(VIEWPORTS)('no panel is collapsed before a run at $width px', async (viewport) => {
  await page.viewport(viewport.width, viewport.height)
  renderApp()
  await loadExample()

  for (const [framework, runLabel] of [
    ['Noisy Harmonic Grammar', 'Run Noisy HG'],
    ['Stochastic OT', 'Run GLA'],
  ]) {
    await page.getByText(framework, { exact: true }).click()
    await expect.element(page.getByText(runLabel)).toBeVisible()
    await settle()
    await expect.element(toggle('Expand')).not.toBeInTheDocument()
  }
})

test('using a form control expands the section; other clicks do not', async () => {
  await page.viewport(1280, 800)
  render(
    <ExpandableSection>
      <p>Some text</p>
      <label>
        <input type="radio" style={{ display: 'none' }} />
        An option
      </label>
      <div style={{ height: 3000 }} />
    </ExpandableSection>,
  )

  await expect.element(toggle('Expand')).toBeVisible()
  await page.getByText('Some text').click()
  await expect.element(toggle('Expand')).toBeVisible()

  await page.getByText('An option').click()
  await expect.element(toggle('Collapse')).toBeVisible()

  // The user can still collapse it by hand
  await toggle('Collapse').click()
  await expect.element(toggle('Expand')).toBeVisible()
})
