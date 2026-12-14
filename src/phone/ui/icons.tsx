/** Icons for the phone layout, drawn like the file bar's (16×16, 1.2 stroke, current colour). */
import type { ReactNode } from 'react'

const Svg = ({ children }: { children: ReactNode }) => (
  <svg className="ph-icon" viewBox="0 0 16 16" width="20" height="20" fill="none" stroke="currentColor" strokeWidth={1.2} strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" focusable="false">
    {children}
  </svg>
)

export const PhIcon = {
  Undo: () => <Svg><path d="M5.5 4L2.5 7l3 3" /><path d="M2.5 7h7a4 4 0 0 1 0 8H7" /></Svg>,
  Redo: () => <Svg><path d="M10.5 4l3 3-3 3" /><path d="M13.5 7h-7a4 4 0 0 0 0 8H9" /></Svg>,
  Search: () => <Svg><circle cx="7" cy="7" r="4.5" /><path d="M10.5 10.5l4 4" /></Svg>,
  More: () => <Svg><circle cx="3" cy="8" r=".9" fill="currentColor" /><circle cx="8" cy="8" r=".9" fill="currentColor" /><circle cx="13" cy="8" r=".9" fill="currentColor" /></Svg>,
  Close: () => <Svg><path d="M3.5 3.5l9 9M12.5 3.5l-9 9" /></Svg>,
  Edit: () => <Svg><path d="M2.5 13.5l.6-2.9 7.6-7.6 2.3 2.3-7.6 7.6z" /><path d="M9.3 4.4l2.3 2.3" /></Svg>,
  Bold: () => <Svg><path d="M4.5 2.5h4.2a2.7 2.7 0 0 1 0 5.4H4.5zM4.5 7.9h5a2.8 2.8 0 0 1 0 5.6h-5z" strokeWidth={1.6} /></Svg>,
  Italic: () => <Svg><path d="M6.5 2.5h6M3.5 13.5h6M9.5 2.5l-3 11" /></Svg>,
  Fill: () => <Svg><path d="M3 8.5l5-5 5 5-5 5z" /><path d="M13.5 11.5c.6 1 .9 1.6.9 2a.9.9 0 0 1-1.8 0c0-.4.3-1 .9-2z" fill="currentColor" /></Svg>,
  Format: () => <Svg><path d="M2 4.5h12M2 8h12M2 11.5h12" strokeWidth={0.8} /><path d="M3.5 3v10M12.5 3v10" strokeWidth={0.8} /><text x="8" y="10.5" fontSize="7" textAnchor="middle" fill="currentColor" stroke="none">#</text></Svg>,
  Clear: () => <Svg><path d="M6 3.5h7.5v9H6L2.5 8z" /><path d="M7.5 6l4 4M11.5 6l-4 4" /></Svg>,
  SortAsc: () => <Svg><path d="M4 2.5v11M1.5 11l2.5 2.5L6.5 11" /><text x="11" y="7" fontSize="5.5" textAnchor="middle" fill="currentColor" stroke="none">A</text><text x="11" y="14" fontSize="5.5" textAnchor="middle" fill="currentColor" stroke="none">Z</text></Svg>,
  SortDesc: () => <Svg><path d="M4 2.5v11M1.5 11l2.5 2.5L6.5 11" /><text x="11" y="7" fontSize="5.5" textAnchor="middle" fill="currentColor" stroke="none">Z</text><text x="11" y="14" fontSize="5.5" textAnchor="middle" fill="currentColor" stroke="none">A</text></Svg>,
  Filter: () => <Svg><path d="M2 3h12l-4.5 5.5V13l-3 1.5V8.5z" /></Svg>,
  Slicer: () => <Svg><path d="M2 2.5h12v11H2z" /><path d="M4 5h8M4 8h8M4 11h5" /></Svg>,
  RowAbove: () => <Svg><path d="M2 8.5h12v5H2z" /><path d="M8 1.5v5M5.5 4h5" /></Svg>,
  RowBelow: () => <Svg><path d="M2 2.5h12v5H2z" /><path d="M8 9.5v5M5.5 12h5" /></Svg>,
  ColLeft: () => <Svg><path d="M8.5 2h5v12h-5z" /><path d="M1.5 8h5M4 5.5v5" /></Svg>,
  ColRight: () => <Svg><path d="M2.5 2h5v12h-5z" /><path d="M9.5 8h5M12 5.5v5" /></Svg>,
  DeleteRow: () => <Svg><path d="M2 5.5h12v5H2z" /><path d="M6 6.5l4 3M10 6.5l-4 3" /></Svg>,
  DeleteCol: () => <Svg><path d="M5.5 2h5v12h-5z" /><path d="M6.5 6l3 4M9.5 6l-3 4" /></Svg>,
  Comment: () => <Svg><path d="M2 2.5h12v8.5H7l-3 2.5V11H2z" /></Svg>,
  Freeze: () => <Svg><path d="M2 2h12v12H2z" /><path d="M2 6h12M6 2v12" strokeWidth={1.8} /></Svg>,
  ZoomIn: () => <Svg><circle cx="7" cy="7" r="4.5" /><path d="M10.5 10.5l4 4M5 7h4M7 5v4" /></Svg>,
  ZoomOut: () => <Svg><circle cx="7" cy="7" r="4.5" /><path d="M10.5 10.5l4 4M5 7h4" /></Svg>,
  Notebook: () => <Svg><path d="M3.5 1.5h9v13h-9z" /><path d="M2 4h3M2 8h3M2 12h3" /><path d="M7 5h4M7 7.5h4" /></Svg>,
  Dashboard: () => <Svg><path d="M1.5 2.5h13v11h-13z" /><path d="M3.5 10.5l2.5-3 2 2 3.5-4.5" /></Svg>,
  Range: () => <Svg><path d="M2.5 2.5h4v4h-4z" /><path d="M9.5 9.5h4v4h-4z" /><path d="M6.5 6.5l3 3" strokeDasharray="1.5 1.5" /></Svg>,
  Copy: () => <Svg><path d="M5.5 5.5h8v8h-8z" /><path d="M10.5 5.5v-3h-8v8h3" /></Svg>,
  Cut: () => <Svg><circle cx="4.5" cy="12" r="2" /><circle cx="11.5" cy="12" r="2" /><path d="M5.8 10.5L12 2.5M10.2 10.5L4 2.5" /></Svg>,
  Paste: () => <Svg><path d="M4.5 2.5h-2v12h11v-12h-2" /><path d="M5.5 1.5h5v2.5h-5z" /></Svg>,
  Assistant: () => <Svg><path d="M7 1.5l1.3 3.7L12 6.5 8.3 7.8 7 11.5 5.7 7.8 2 6.5l3.7-1.3z" /><path d="M12 10.5l.6 1.4 1.4.6-1.4.6-.6 1.4-.6-1.4-1.4-.6 1.4-.6z" /></Svg>,
  Data: () => <Svg><ellipse cx="8" cy="3.5" rx="5.5" ry="2" /><path d="M2.5 3.5v9c0 1.1 2.5 2 5.5 2s5.5-.9 5.5-2v-9M2.5 8c0 1.1 2.5 2 5.5 2s5.5-.9 5.5-2" /></Svg>,
  Sheets: () => <Svg><path d="M2 3h12M2 8h12M2 13h12" /></Svg>,
  Plus: () => <Svg><path d="M8 3v10M3 8h10" /></Svg>,
  Handle: () => <Svg><path d="M4 10l4-4 4 4" /></Svg>,
}
