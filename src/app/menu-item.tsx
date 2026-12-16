/**
 * A menu item of the app's own menus (the file bar's Export ▾, suggestions, the query editor's
 * column menu). Its accessible name is its visible label (WCAG 2.5.3 label in name: speech
 * control users say what they see); a longer description goes to `aria-description` and the
 * `title` tooltip. A bare `title` on a button is used as its name by some accessibility tools,
 * so the label is also given explicitly as `aria-label`.
 */
import type { ButtonHTMLAttributes, ReactNode } from 'react'

export interface MenuItemProps extends Omit<ButtonHTMLAttributes<HTMLButtonElement>, 'title' | 'aria-label' | 'children' | 'role' | 'type'> {
  /** The visible text, and the accessible name. */
  label: string
  /** Shown as a tooltip and read after the name. */
  description?: string
  role?: 'menuitem' | 'menuitemradio' | 'menuitemcheckbox'
  children?: ReactNode
}

/** Accessibility attributes of a menu item with `label` and an optional `description`. */
export function menuItemProps(label: string, description?: string): { 'aria-label': string; 'aria-description'?: string; title?: string } {
  return description ? { 'aria-label': label, 'aria-description': description, title: description } : { 'aria-label': label }
}

export function MenuItem({ label, description, role = 'menuitem', children, ...rest }: MenuItemProps) {
  return (
    <button type="button" role={role} {...rest} {...menuItemProps(label, description)}>
      {children ?? label}
    </button>
  )
}
