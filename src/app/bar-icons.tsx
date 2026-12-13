/**
 * Icons for the top file bar, drawn like the ribbon icons (16×16, 1.2 stroke,
 * current colour), and the app's logo (the same picture as public/icons/icon.svg).
 */
import type { ReactNode } from 'react'

const Svg = ({ children }: { children: ReactNode }) => (
  <svg className="app-bar__icon" viewBox="0 0 16 16" width="15" height="15" fill="none" stroke="currentColor" strokeWidth={1.2} strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
    {children}
  </svg>
)

export const BarIcon = {
  New: () => <Svg><path d="M3.5 1.5h6l3 3v10h-9z" /><path d="M9.5 1.5v3h3" /><path d="M8 7.5v4.5M5.75 9.75h4.5" /></Svg>,
  Template: () => <Svg><path d="M2 2h12v12H2z" /><path d="M2 5.5h12M6 5.5V14" /><path d="M8 8h4M8 10.5h4" strokeWidth={0.9} /></Svg>,
  Open: () => <Svg><path d="M1.5 3.5h4l1.5 1.5h6.5v2" /><path d="M1.5 3.5v9h11l2-5.5h-11l-2 5.5" /></Svg>,
  Save: () => <Svg><path d="M2.5 2.5h9l2 2v9h-11z" /><path d="M5 2.5v3.5h5.5V2.5" /><path d="M5 13.5V9.5h6v4" /></Svg>,
  SaveAs: () => <Svg><path d="M2.5 2.5h9l2 2v3" /><path d="M2.5 2.5v11h5" /><path d="M5 2.5v3.5h5.5V2.5" /><path d="M9.5 14.5l.4-1.8 3.6-3.6 1.4 1.4-3.6 3.6z" /></Svg>,
  Share: () => <Svg><circle cx="6" cy="5" r="2.3" /><path d="M1.8 13.5c.6-2.4 2.2-3.7 4.2-3.7s3.6 1.3 4.2 3.7" /><path d="M11 3.5a2.2 2.2 0 0 1 0 4M12.5 9.9c1 .5 1.6 1.7 1.9 3.1" /></Svg>,
  OpenShared: () => <Svg><path d="M1.5 4h4l1.5 1.5h7.5v8h-13z" /><circle cx="8" cy="8.6" r="1.2" /><path d="M5.6 12.4c.4-1.3 1.3-2 2.4-2s2 .7 2.4 2" /></Svg>,
  History: () => <Svg><path d="M2.5 8a5.5 5.5 0 1 0 1.6-3.9" /><path d="M2.5 2.5v2.5H5" /><path d="M8 5v3l2 1.5" /></Svg>,
  Print: () => <Svg><path d="M4.5 6V2.5h7V6" /><path d="M4.5 11.5h-2v-5h11v5h-2" /><path d="M4.5 9.5h7v4h-7z" /></Svg>,
  Export: () => <Svg><path d="M3.5 1.5h6l3 3v3" /><path d="M3.5 1.5v13h5" /><path d="M9.5 1.5v3h3" /><path d="M10 12h4.5M12.5 10l2 2-2 2" /></Svg>,
  Install: () => <Svg><path d="M8 2v8M5 7l3 3 3-3" /><path d="M2.5 11v2.5h11V11" /></Svg>,
}

export function AppLogo() {
  return (
    <svg className="app-bar__logo" viewBox="0 0 100 100" width="22" height="22" role="img" aria-label="Spreadsheet">
      <rect x="4" y="4" width="92" height="92" rx="20" fill="#1f6feb" />
      <rect x="20" y="20" width="60" height="60" fill="#ffffff" />
      <rect x="20" y="20" width="60" height="13.2" fill="#d6e4fb" />
      <path d="M38 20v60M59 20v60M20 33.2h60M20 48.8h60M20 64.4h60" stroke="#9db7e8" strokeWidth="2.2" />
      <g fill="#2da44e"><rect x="62" y="64.4" width="6" height="13" /><rect x="69.2" y="54.8" width="6" height="22.6" /></g>
    </svg>
  )
}
