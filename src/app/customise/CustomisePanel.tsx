/**
 * Customise: the app's look and a few switches in one place (theme, layout, features).
 * Opened from the file bar's gear, View → Appearance → Customise…, or the command palette.
 * Everything here is a per-browser preference (src/app/ui-settings.ts) except gridlines,
 * which belong to the active sheet and are saved with the workbook.
 *
 * A lazy chunk: App.tsx imports it the first time the panel opens.
 */
import { type ReactNode, useEffect, useRef, useState, useSyncExternalStore } from 'react'
import { openBackupDialog } from '../../backup/open'
import { getBackupSettings, getBackupStatus, subscribeBackupSettings, subscribeBackupStatus } from '../../backup/settings'
import { LINT_RULE_INFO, LINT_RULES } from '../../lint/rules'
import { onSuggestionsSetting, setSuggestionsEnabled, suggestionsEnabled } from '../../suggest/settings'
import { ACCENT_PRESETS } from '../accent'
import { PrefIcon } from '../bar-icons'
import { setColorSchemeSetting } from '../theme'
import { type BarLabels, type ColorSchemeSetting, getUiSettings, type LayoutSetting, PHONE_ZOOMS, resetUiSettings, type RibbonStyle, setUiSettings, subscribeUiSettings, type UiSettings } from '../ui-settings'
import { useEscapeToClose } from '../use-escape'
import './customise.css'

export interface CustomisePanelProps {
  onClose: () => void
  /** The active sheet's gridlines: null when no sheet is open. */
  gridlines: { get(): boolean | null; set(show: boolean): void }
}

const THEMES: Array<{ id: ColorSchemeSetting; name: string; hint: string }> = [
  { id: 'system', name: 'System', hint: 'Light or dark, as the operating system' },
  { id: 'light', name: 'Light', hint: 'The standard light look' },
  { id: 'dark', name: 'Dark', hint: 'The standard dark look' },
  { id: 'blackout', name: 'Blackout', hint: 'True black, for OLED screens and dark rooms' },
  { id: 'paper', name: 'Paper', hint: 'Warm paper and ink, like an e-reader' },
  { id: 'stealth', name: 'Stealth', hint: 'Black, with everything a dim grey' },
]

const RIBBON_STYLES: Array<{ id: RibbonStyle; name: string; hint: string; icon: () => ReactNode }> = [
  { id: 'excel', name: 'Excel', hint: 'Named buttons in groups, as in Excel', icon: PrefIcon.RibbonExcel },
  { id: 'classic', name: 'Classic', hint: 'One row of icons under the tabs', icon: PrefIcon.RibbonClassic },
  { id: 'compact', name: 'Compact', hint: 'One row, the tabs in a menu', icon: PrefIcon.RibbonCompact },
]

const LAYOUTS: Array<{ id: LayoutSetting; name: string; hint: string }> = [
  { id: 'auto', name: 'Auto', hint: 'Phone layout on narrow touch screens, desktop everywhere else' },
  { id: 'desktop', name: 'Desktop', hint: 'Ribbon and file bar, whatever the screen' },
  { id: 'phone', name: 'Phone', hint: 'Compact bar and a tools sheet at the bottom, for touch' },
]

const LABELS: Array<{ id: BarLabels; name: string }> = [
  { id: 'auto', name: 'Auto' },
  { id: 'always', name: 'Always' },
  { id: 'never', name: 'Icons only' },
]

function Toggle({ icon, label, hint, checked, onChange }: { icon: ReactNode; label: string; hint?: string; checked: boolean; onChange: (on: boolean) => void }) {
  return (
    <label className="cz-row">
      <span className="cz-row__icon">{icon}</span>
      <span className="cz-row__text">
        <span className="cz-row__label">{label}</span>
        {hint && <span className="cz-row__hint">{hint}</span>}
      </span>
      <input type="checkbox" role="switch" className="cz-switch" aria-label={label} checked={checked} onChange={(event) => onChange(event.target.checked)} />
    </label>
  )
}

export default function CustomisePanel({ onClose, gridlines }: CustomisePanelProps) {
  const settings = useSyncExternalStore(subscribeUiSettings, getUiSettings)
  const suggestions = useSyncExternalStore(onSuggestionsSetting, suggestionsEnabled)
  const backup = useSyncExternalStore(subscribeBackupSettings, getBackupSettings)
  const backupStatus = useSyncExternalStore(subscribeBackupStatus, getBackupStatus)
  const [showGridlines, setShowGridlines] = useState<boolean | null>(() => gridlines.get())
  const panelRef = useRef<HTMLDivElement>(null)
  useEscapeToClose(onClose)

  useEffect(() => {
    panelRef.current?.focus()
  }, [])

  const set = (patch: Partial<UiSettings>) => setUiSettings(patch)

  return (
    <div
      ref={panelRef}
      className="cz-panel"
      role="dialog"
      aria-label="Customise"
      tabIndex={-1}
      onKeyDown={(event) => {
        // The panel has switches but no text fields, so Esc on any of them closes it.
        if (event.key !== 'Escape' || event.defaultPrevented) return
        event.preventDefault()
        onClose()
      }}
    >
      <div className="cz-head">
        <h2 className="cz-title">Customise</h2>
        <button type="button" className="cz-icon-button" aria-label="Close" title="Close (Esc)" onClick={onClose}><PrefIcon.Close /></button>
      </div>

      <section className="cz-section" aria-labelledby="cz-theme">
        <h3 id="cz-theme" className="cz-section__title"><PrefIcon.Theme /> Theme</h3>
        <div className="cz-swatches" role="radiogroup" aria-label="Theme">
          {THEMES.map((theme) => (
            <button
              key={theme.id}
              type="button"
              role="radio"
              aria-checked={settings.theme === theme.id}
              className={`cz-swatch${settings.theme === theme.id ? ' cz-swatch--on' : ''}`}
              title={theme.hint}
              onClick={() => setColorSchemeSetting(theme.id)}
            >
              <span className={`cz-preview cz-preview--${theme.id}`} aria-hidden="true">
                <span className="cz-preview__bar" />
                <span className="cz-preview__grid" />
                <span className="cz-preview__cell" />
              </span>
              <span className="cz-swatch__name">{theme.name}</span>
            </button>
          ))}
        </div>
        <div className="cz-accent">
          <span className="cz-accent__label" id="cz-accent">Accent colour</span>
          <div className="cz-accent__choices" role="radiogroup" aria-labelledby="cz-accent">
            <button type="button" role="radio" aria-checked={settings.accent === null} className={`cz-accent__default${settings.accent === null ? ' cz-accent--on' : ''}`} title="The theme's own accent colour" onClick={() => setUiSettings({ accent: null })}>Default</button>
            {ACCENT_PRESETS.map((preset) => (
              <button
                key={preset.hex}
                type="button"
                role="radio"
                aria-checked={settings.accent === preset.hex}
                aria-label={preset.name}
                title={preset.name}
                className={`cz-accent__dot${settings.accent === preset.hex ? ' cz-accent--on' : ''}`}
                style={{ background: preset.hex }}
                onClick={() => setUiSettings({ accent: preset.hex })}
              />
            ))}
            <label className={`cz-accent__custom${settings.accent && !ACCENT_PRESETS.some((p) => p.hex === settings.accent) ? ' cz-accent--on' : ''}`} title="Any colour">
              <input type="color" aria-label="Custom accent colour" value={settings.accent ?? '#3370ff'} onChange={(event) => setUiSettings({ accent: event.target.value })} />
            </label>
          </div>
        </div>
      </section>

      <section className="cz-section" aria-labelledby="cz-layout">
        <h3 id="cz-layout" className="cz-section__title"><PrefIcon.Ribbon /> Layout</h3>
        <div className="cz-row">
          <span className="cz-row__icon"><PrefIcon.Phone /></span>
          <span className="cz-row__text">
            <span className="cz-row__label" id="cz-layout-mode">Layout</span>
            <span className="cz-row__hint">{LAYOUTS.find((option) => option.id === settings.layout)?.hint}</span>
          </span>
          <span className="cz-segments" role="radiogroup" aria-labelledby="cz-layout-mode">
            {LAYOUTS.map((option) => (
              <button key={option.id} type="button" role="radio" aria-checked={settings.layout === option.id} title={option.hint} className={`cz-segment${settings.layout === option.id ? ' cz-segment--on' : ''}`} onClick={() => set({ layout: option.id })}>
                {option.name}
              </button>
            ))}
          </span>
        </div>
        {settings.layout !== 'desktop' && (
          <label className="cz-row">
            <span className="cz-row__icon"><PrefIcon.Zoom /></span>
            <span className="cz-row__text">
              <span className="cz-row__label">Phone zoom</span>
              <span className="cz-row__hint">Sheets start at this zoom in the phone layout</span>
            </span>
            <select className="cz-select" aria-label="Phone zoom" value={settings.phoneZoom} onChange={(event) => set({ phoneZoom: Number(event.target.value) })}>
              {PHONE_ZOOMS.map((zoom) => <option key={zoom} value={zoom}>{zoom}%</option>)}
            </select>
          </label>
        )}
        <Toggle icon={<PrefIcon.AutoHide />} label="Auto-hide file bar" hint="Shows when the pointer reaches the top edge" checked={settings.autoHideBar} onChange={(on) => set({ autoHideBar: on })} />
        <div className="cz-row">
          <span className="cz-row__icon"><PrefIcon.Labels /></span>
          <span className="cz-row__text">
            <span className="cz-row__label" id="cz-labels">File bar labels</span>
            <span className="cz-row__hint">Auto hides the words in narrow windows</span>
          </span>
          <span className="cz-segments" role="radiogroup" aria-labelledby="cz-labels">
            {LABELS.map((option) => (
              <button key={option.id} type="button" role="radio" aria-checked={settings.barLabels === option.id} className={`cz-segment${settings.barLabels === option.id ? ' cz-segment--on' : ''}`} onClick={() => set({ barLabels: option.id })}>
                {option.name}
              </button>
            ))}
          </span>
        </div>
        <Toggle icon={<PrefIcon.FormulaBar />} label="Formula bar" checked={settings.formulaBar} onChange={(on) => set({ formulaBar: on })} />
        <Toggle icon={<PrefIcon.SheetTabs />} label="Sheet tabs" checked={settings.sheetTabs} onChange={(on) => set({ sheetTabs: on })} />
        <Toggle icon={<PrefIcon.StatusBar />} label="Status bar" hint="Sum, count and zoom under the grid" checked={settings.statusBar} onChange={(on) => set({ statusBar: on })} />
        <div className="cz-row">
          <span className="cz-row__icon"><PrefIcon.Ribbon /></span>
          <span className="cz-row__text">
            <span className="cz-row__label" id="cz-ribbon">Ribbon style</span>
            <span className="cz-row__hint">{RIBBON_STYLES.find((option) => option.id === settings.ribbonStyle)?.hint}</span>
          </span>
          <span className="cz-segments" role="radiogroup" aria-labelledby="cz-ribbon">
            {RIBBON_STYLES.map((option) => (
              <button key={option.id} type="button" role="radio" aria-checked={settings.ribbonStyle === option.id} title={option.hint} className={`cz-segment cz-segment--icon${settings.ribbonStyle === option.id ? ' cz-segment--on' : ''}`} onClick={() => set({ ribbonStyle: option.id })}>
                <option.icon />
                {option.name}
              </button>
            ))}
          </span>
        </div>
        {showGridlines !== null && (
          <Toggle
            icon={<PrefIcon.Gridlines />}
            label="Gridlines on this sheet"
            hint="Saved with the workbook"
            checked={showGridlines}
            onChange={(on) => {
              gridlines.set(on)
              setShowGridlines(gridlines.get())
            }}
          />
        )}
      </section>

      <section className="cz-section" aria-labelledby="cz-features">
        <h3 id="cz-features" className="cz-section__title"><PrefIcon.Suggestions /> Features</h3>
        <Toggle icon={<PrefIcon.Suggestions />} label="Suggestions" hint="Quick-analysis button and Flash Fill preview" checked={suggestions} onChange={setSuggestionsEnabled} />
        <Toggle icon={<PrefIcon.Assistant />} label="AI assistant buttons" hint="Assistant and AI actions on the Start tab" checked={settings.aiButton} onChange={(on) => set({ aiButton: on })} />
        <Toggle icon={<PrefIcon.Motion />} label="Animations" hint="Slides and fades in the app" checked={!settings.reduceMotion} onChange={(on) => set({ reduceMotion: !on })} />
        <Toggle icon={<PrefIcon.Suggestions />} label="Expand tables automatically" hint="Typing right below or beside a table adds the row or column to it" checked={settings.tableAutoExpand} onChange={(on) => set({ tableAutoExpand: on })} />
      </section>

      <section className="cz-section" aria-labelledby="cz-formulas">
        <h3 id="cz-formulas" className="cz-section__title"><PrefIcon.FormulaBar /> Formulas</h3>
        <Toggle icon={<PrefIcon.FormulaBar />} label="Check formulas as I type" hint="Hints under the cell editor and formula bar, with quick fixes" checked={settings.formulaLint} onChange={(on) => set({ formulaLint: on })} />
        {settings.formulaLint && (
          <div className="cz-subrules" role="group" aria-label="Formula checks">
            {LINT_RULES.map((rule) => (
              <label key={rule} className="cz-subrule" title={LINT_RULE_INFO[rule].hint}>
                <input
                  type="checkbox"
                  checked={!settings.lintRulesOff.includes(rule)}
                  onChange={(event) => set({ lintRulesOff: event.target.checked ? settings.lintRulesOff.filter((id) => id !== rule) : [...settings.lintRulesOff, rule] })}
                />
                <span>{LINT_RULE_INFO[rule].label}</span>
              </label>
            ))}
          </div>
        )}
      </section>

      <section className="cz-section" aria-labelledby="cz-backup">
        <h3 id="cz-backup" className="cz-section__title"><PrefIcon.Backup /> Backup</h3>
        <div className="cz-row">
          <span className="cz-row__icon"><PrefIcon.Backup /></span>
          <span className="cz-row__text">
            <span className="cz-row__label">Back up versions to a folder</span>
            <span className="cz-row__hint">
              {backupStatus.state === 'unsupported' ? "Your browser can't write to folders; use the desktop app or Chrome/Edge"
                : backupStatus.state === 'paused' ? 'Paused: the browser needs your permission again'
                  : backup.target ? `To “${backup.folderName ?? 'folder'}”${backup.auto ? '' : ' (automatic backup off)'}` : 'iCloud Drive, Dropbox or any folder; restore on another computer'}
            </span>
          </span>
          <button type="button" className="cz-button" onClick={() => { onClose(); openBackupDialog('backup') }}>{backup.target ? 'Settings…' : 'Choose folder…'}</button>
        </div>
        <div className="cz-row">
          <span className="cz-row__icon"><PrefIcon.Restore /></span>
          <span className="cz-row__text">
            <span className="cz-row__label">Restore from a backup</span>
            <span className="cz-row__hint">Open a backed-up version, or import them into Version History</span>
          </span>
          <button type="button" className="cz-button" onClick={() => { onClose(); openBackupDialog('restore') }}>Restore…</button>
        </div>
      </section>

      <div className="cz-foot">
        <button
          type="button"
          className="cz-reset"
          onClick={() => {
            resetUiSettings()
            setSuggestionsEnabled(true)
          }}
        >
          <PrefIcon.Reset /> Reset to defaults
        </button>
      </div>
    </div>
  )
}
