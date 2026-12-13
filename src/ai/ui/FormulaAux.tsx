/**
 * The "fx ✨" button Univer shows next to the formula bar (its formula-aux UI part).
 * Eager and tiny: the box itself, the request and the checks load with the
 * assistant's chunk the first time it is opened.
 */
import { type ComponentType, lazy, Suspense, useEffect, useState } from 'react'
import { OPEN_FORMULA_BOX_EVENT } from '../current'
import './formula-box.css'

export function createFormulaAux(load: () => Promise<unknown>): ComponentType {
  const Box = lazy(() => load().then(() => import('./FormulaBox')).then((m) => ({ default: m.FormulaBox })))
  return function FormulaAux() {
    const [open, setOpen] = useState(false)
    useEffect(() => {
      const show = () => setOpen(true)
      window.addEventListener(OPEN_FORMULA_BOX_EVENT, show)
      return () => window.removeEventListener(OPEN_FORMULA_BOX_EVENT, show)
    }, [])
    return (
      <div className="ai-fx">
        <button
          type="button"
          className={`ai-fx__button${open ? ' ai-fx__button--open' : ''}`}
          title="Write a formula for the active cell from a description (AI)"
          // Starts with the visible "fx" so speech control ("click fx") finds it (WCAG 2.5.3).
          aria-label="fx Formula from a description"
          aria-expanded={open}
          onClick={() => setOpen((value) => !value)}
        >
          <span className="ai-fx__fx">fx</span>
          <span aria-hidden="true">✨</span>
        </button>
        {open && (
          <Suspense fallback={<div className="ai-fx__box">Loading…</div>}>
            <Box onClose={() => setOpen(false)} />
          </Suspense>
        )}
      </div>
    )
  }
}
