/**
 * Renders a Hasse diagram's DOT source to SVG (VB6 ran GraphViz `dot.exe` to make a .gif).
 * Lazy-loads @viz-js/viz. Exposes the SVG so the window can export it.
 */
import type { Viz } from '@viz-js/viz'
import { useEffect, useRef, useState } from 'react'

let vizInstance: Promise<Viz> | null = null

function getViz(): Promise<Viz> {
  vizInstance ??= import('@viz-js/viz').then(({ instance }) => instance())
  return vizInstance
}

interface HasseImageProps {
  dot: string
  /** VB6 "Fit image to screen" (else original size). */
  fit: boolean
  onRendered?: (svg: SVGSVGElement | null) => void
}

export function HasseImage({ dot, fit, onRendered }: HasseImageProps) {
  const containerRef = useRef<HTMLDivElement>(null)
  const [error, setError] = useState<string | null>(null)
  const [loading, setLoading] = useState(true)
  const onRenderedRef = useRef(onRendered)
  useEffect(() => {
    onRenderedRef.current = onRendered
  })

  useEffect(() => {
    let cancelled = false
    setLoading(true)
    setError(null)
    getViz()
      .then((viz) => {
        if (cancelled || !containerRef.current) return
        const svg = viz.renderSVGElement(dot)
        containerRef.current.replaceChildren(svg)
        onRenderedRef.current?.(svg)
      })
      .catch((err: unknown) => {
        if (!cancelled) setError(String(err))
      })
      .finally(() => {
        if (!cancelled) setLoading(false)
      })
    return () => {
      cancelled = true
    }
  }, [dot])

  return (
    <>
      {loading && <p>Drawing the diagram…</p>}
      {error && <p className="status-message status-message--error">{error}</p>}
      <div
        ref={containerRef}
        className={`hasse-svg-container${fit ? '' : ' hasse-svg-container--original'}`}
        data-testid="hasse-diagram"
      />
    </>
  )
}

/** The rendered SVG as an SVG file. */
export function svgBlob(svg: SVGSVGElement): Blob {
  return new Blob([new XMLSerializer().serializeToString(svg)], { type: 'image/svg+xml' })
}

/** The rendered SVG as a PNG at twice its size, on white. */
export function pngBlob(svg: SVGSVGElement): Promise<Blob> {
  const vb = svg.viewBox.baseVal
  const width = (vb?.width || svg.width.baseVal.value || 400) * 2
  const height = (vb?.height || svg.height.baseVal.value || 300) * 2
  const url = URL.createObjectURL(svgBlob(svg))
  return new Promise((resolve, reject) => {
    const img = new Image()
    img.onload = () => {
      const canvas = document.createElement('canvas')
      canvas.width = width
      canvas.height = height
      const ctx = canvas.getContext('2d')
      if (!ctx) {
        reject(new Error('No canvas'))
        return
      }
      ctx.fillStyle = 'white'
      ctx.fillRect(0, 0, width, height)
      ctx.drawImage(img, 0, 0, width, height)
      URL.revokeObjectURL(url)
      canvas.toBlob((blob) => (blob ? resolve(blob) : reject(new Error('PNG export failed'))))
    }
    img.onerror = () => reject(new Error('Could not load the diagram image'))
    img.src = url
  })
}
