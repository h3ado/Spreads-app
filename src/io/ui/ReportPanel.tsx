import { useState } from 'react'
import type { ReportItem } from '../xlsx/report'
import './io-ui.css'

/**
 * What an import or export dropped or approximated: a one-line summary with
 * "Details" and a close button, shown after Open and Export.
 */
export interface FileReportView {
  /** "Imported Budget.xlsx" / "Exported Budget.xlsx". */
  title: string
  items: ReportItem[]
}

const SEVERITY_LABEL: Record<ReportItem['severity'], string> = {
  dropped: 'Left out',
  approximated: 'Approximated',
  info: 'Note',
}

export function ReportPanel({ report, onClose }: { report: FileReportView; onClose: () => void }) {
  const [open, setOpen] = useState(false)
  const problems = report.items.filter((item) => item.severity !== 'info')
  const summary = problems.length
    ? `${problems.length} item${problems.length === 1 ? '' : 's'} could not be carried over exactly`
    : 'Everything was carried over'
  return (
    <section className="io-report" role="status" aria-live="polite">
      <div className="io-report__bar">
        <strong>{report.title}</strong>
        <span className="io-report__summary">{summary}</span>
        {report.items.length > 0 && (
          <button type="button" className="io-report__link" aria-expanded={open} onClick={() => setOpen((value) => !value)}>
            {open ? 'Hide details' : 'Details'}
          </button>
        )}
        <button type="button" className="io-report__close" aria-label="Close" onClick={onClose}>×</button>
      </div>
      {open && (
        <ul className="io-report__list">
          {[...report.items].sort((a, b) => order(a) - order(b)).map((item, i) => (
            <li key={i} className={`io-report__item io-report__item--${item.severity}`}>
              <span className="io-report__tag">{SEVERITY_LABEL[item.severity]}</span>
              <span className="io-report__part">{item.part}</span>
              <span>{item.message}{item.count > 1 ? ` (${item.count}×)` : ''}</span>
            </li>
          ))}
        </ul>
      )}
    </section>
  )
}

function order(item: ReportItem): number {
  return item.severity === 'dropped' ? 0 : item.severity === 'approximated' ? 1 : 2
}
