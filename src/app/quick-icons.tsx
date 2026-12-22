/** Line icons for the title bar's quick access buttons (original artwork, currentColor). */
import type { ReactNode } from 'react'

const Svg = ({ children }: { children: ReactNode }) => (
  <svg className="app-bar__icon" width="16" height="16" viewBox="0 0 16 16" fill="none" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">{children}</svg>
)

export const QuickIcon = {
  Undo: () => <Svg><path d="M5.5 3 2.5 6l3 3" /><path d="M2.5 6h7a4 4 0 0 1 0 8H6" /></Svg>,
  Redo: () => <Svg><path d="M10.5 3l3 3-3 3" /><path d="M13.5 6h-7a4 4 0 0 0 0 8H10" /></Svg>,
  More: () => <Svg><circle cx="3.5" cy="8" r="0.9" fill="currentColor" /><circle cx="8" cy="8" r="0.9" fill="currentColor" /><circle cx="12.5" cy="8" r="0.9" fill="currentColor" /></Svg>,
  Share: () => <Svg><path d="M9.5 2.5 13.5 6l-4 3.5V7.3C6.5 7.3 4.6 8.4 3.5 10.5 3.8 7 5.800 4.900 9.5 4.700z" /><path d="M12.500 10.500v3h-10v-7" /></Svg>,
  Search: () => <Svg><circle cx="7" cy="7" r="4.2" /><path d="m10.2 10.2 3.3 3.3" /></Svg>,
}
