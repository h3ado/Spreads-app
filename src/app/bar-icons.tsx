/**
 * Icons for the top file bar (from the icon kit, src/icons), the Customise panel's option icons
 * (16×16 line drawings, 1.2 stroke in the current colour), and the app's logo (the same
 * Spreads mark as public/icons/icon.svg: a white S on near-black with a green grid).
 */
import type { ReactNode } from 'react'
import { icon } from '../icons'

/**
 * Colour families for the remaining line icons (Backup, Restore), by meaning (Customise › Coloured
 * icons; --sa-ic-* in app.css, per theme; plain text colour when turned off or in Stealth).
 */
export type IconTone = 'blue' | 'green' | 'teal' | 'amber' | 'orange' | 'purple' | 'red' | 'slate'

/** One icon in the file bar's drawing style (16×16 box, 1.2 stroke), coloured by `tone`. */
export const Svg = ({ children, tone }: { children: ReactNode; tone?: IconTone }) => (
  <svg className="app-bar__icon" viewBox="0 0 16 16" width="15" height="15" fill="none" stroke="currentColor" strokeWidth={1.2} strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" style={tone ? { color: `var(--sa-ic-${tone})` } : undefined}>
    {children}
  </svg>
)

/** A file bar icon from the icon kit (src/icons): 16 px, many-coloured, one colour when Coloured icons is off. */
const kit = (name: string) => () => icon(name, 16, { className: 'app-bar__icon' })

/** The house of the Home page (also BarIcon.Home). */
export const HomeIcon = kit('home')

export const BarIcon = {
  New: kit('file-new'),
  Template: kit('file-template'),
  Open: kit('file-open'),
  Save: kit('file-save'),
  SaveAs: kit('file-save-as'),
  Share: kit('file-share'),
  OpenShared: kit('file-open-shared'),
  History: kit('file-history'),
  Print: kit('file-print'),
  Export: kit('file-export'),
  Install: kit('file-install'),
  Settings: kit('file-settings'),
  /** The Customise panel's button (a painter's palette). */
  Customise: kit('file-customise'),
  Home: HomeIcon,
}


/** Icons beside the options in the Customise panel (same drawing style). */
export const PrefIcon = {
  Theme: () => <Svg><path d="M8 2a6 6 0 1 0 0 12z" fill="currentColor" /><path d="M8 2a6 6 0 1 1 0 12" /></Svg>,
  AutoHide: () => <Svg><path d="M1.5 2.5h13" /><path d="M2 5h12v2.5H2z" strokeDasharray="1.4 1.2" /><path d="M8 14V9.5M5.8 11.5 8 9.3l2.2 2.2" /></Svg>,
  Labels: () => <Svg><path d="M1.5 4.5h4v4h-4z" /><path d="M7.5 5.5h7M7.5 7.5h5" /><path d="M1.5 11.5h13" strokeWidth={0.9} /></Svg>,
  FormulaBar: () => <Svg><path d="M1.5 3.5h13v4h-13z" /><path d="M3.6 6.5l.5-2.2c.1-.5.5-.6.9-.5" strokeWidth={1} /><path d="M3.2 5.1h1.6" strokeWidth={0.9} /><path d="M1.5 10h13M1.5 12.5h13" strokeWidth={0.9} /></Svg>,
  SheetTabs: () => <Svg><path d="M1.5 2.5h13v7h-13z" strokeWidth={0.9} /><path d="M2.5 9.5v3.5h4l1-3.5M7.5 9.5l.8 3.5h3.5l.7-3.5" /></Svg>,
  StatusBar: () => <Svg><path d="M1.5 2.5h13v11h-13z" /><path d="M1.5 10.5h13" /><path d="M3.5 12h3M10 12h2.5" strokeWidth={0.9} /></Svg>,
  Gridlines: () => <Svg><path d="M2 2h12v12H2z" /><path d="M6 2v12M10 2v12M2 6h12M2 10h12" strokeWidth={0.8} /></Svg>,
  Ribbon: () => <Svg><path d="M1.5 3.5h13v5h-13z" /><path d="M3.5 6h2M7 6h2M10.5 6h2" strokeWidth={1.4} /><path d="M8 13.5v-3M6.5 12 8 13.5 9.5 12" /></Svg>,
  /** Ribbon styles: large buttons with names under them; one row of icons; one row with a tab menu. */
  RibbonExcel: () => <Svg><path d="M1.5 2.5h13v11h-13z" /><path d="M3.5 5h3v3h-3z" /><path d="M3.5 10h3" strokeWidth={0.9} /><path d="M8.5 5h4M8.5 7.5h4M8.5 10h4" strokeWidth={0.9} /></Svg>,
  RibbonClassic: () => <Svg><path d="M1.5 4.5h13v7h-13z" /><path d="M1.5 7h13" strokeWidth={0.9} /><path d="M3.5 9.3h1.5M6.5 9.3h1.5M9.5 9.3h1.5" strokeWidth={1.3} /></Svg>,
  RibbonCompact: () => <Svg><path d="M1.5 6h13v4.5h-13z" /><path d="M3.3 8.3h2.4" /><path d="M8 8.3h1.2M10.5 8.3h1.2M13 8.3h0" strokeWidth={1.3} /></Svg>,
  Suggestions: () => <Svg><path d="M8 1.5a4.5 4.5 0 0 0-2.5 8.2V11.5h5V9.7A4.5 4.5 0 0 0 8 1.5z" /><path d="M6 13.5h4M7 15h2" /></Svg>,
  Assistant: () => <Svg><path d="M7 1.5l1.3 3.7L12 6.5 8.3 7.8 7 11.5 5.7 7.8 2 6.5l3.7-1.3z" /><path d="M12.5 10l.6 1.4 1.4.6-1.4.6-.6 1.4-.6-1.4-1.4-.6 1.4-.6z" strokeWidth={0.9} /></Svg>,
  Motion: () => <Svg><circle cx="10.5" cy="8" r="3" /><path d="M1.5 6h4M2.5 8h3M1.5 10h4" /></Svg>,
  Reset: () => <Svg><path d="M2.5 8a5.5 5.5 0 1 0 1.6-3.9" /><path d="M2.5 2.5v2.5H5" /></Svg>,
  Phone: () => <Svg><path d="M4.5 1.5h7v13h-7z" /><path d="M7 12.5h2" /></Svg>,
  Zoom: () => <Svg><circle cx="7" cy="7" r="4.5" /><path d="M10.5 10.5l4 4M5 7h4M7 5v4" /></Svg>,
  Close: () => <Svg><path d="M3.5 3.5l9 9M12.5 3.5l-9 9" /></Svg>,
  /** A folder with an arrow into it (Backup, src/backup). */
  Backup: () => <Svg tone="green"><path d="M1.5 4.5h4.5l1.5 1.5h7v7.5h-13z" /><path d="M8 7.5v4M6.3 9.8 8 11.5l1.7-1.7" /></Svg>,
  Restore: () => <Svg tone="amber"><path d="M1.5 4.5h4.5l1.5 1.5h7v7.5h-13z" /><path d="M8 11.5v-4M6.3 9.2 8 7.5l1.7 1.7" /></Svg>,
}

/** The letter mark's "S", drawn as one stroke (no font needed) in a 100 × 100 box; scripts/lib/icon-art.mjs draws the same curve. */
export const LOGO_S_PATH = 'M66 34C62 27 54 25 48 25 39 25 33 30 33 37 33 45 41 48 50 50 59 52 67 55 67 63 67 70 60 75 51 75 44 75 37 72 34 66'
/** The mark's faint 4 × 4 cell grid (drawn only where the logo is large enough to show it crisply). */
const LOGO_GRID_PATH = [27, 50, 73].map((p) => `M${p} 8V92M8 ${p}H92`).join('')

/**
 * The Spreads mark: a white "S" on a near-black rounded square with a green grid, the same design
 * as the favicon, the PWA icons and the Mac app icon (scripts/lib/icon-art.mjs). `grid` adds the
 * faint cell grid the larger icons have.
 */
export function AppLogo({ size = 22, grid = false }: { size?: number; grid?: boolean }) {
  return (
    <svg className="app-bar__logo" viewBox="0 0 100 100" width={size} height={size} role="img" aria-label="Spreads">
      {/* A near-black square (with a hairline edge so it stays visible on dark bars) and a white S. */}
      <rect x="4" y="4" width="92" height="92" rx="22" fill="#14161a" stroke="rgb(255 255 255 / 14%)" strokeWidth="2" />
      {grid && <path d={LOGO_GRID_PATH} stroke="#2fb36b" strokeOpacity="0.55" strokeWidth="1.6" />}
      <path d={LOGO_S_PATH} fill="none" stroke="#fff" strokeWidth="13" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  )
}
