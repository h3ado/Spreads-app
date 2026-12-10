/**
 * Option buttons work in groups, as in Excel: the buttons inside one group box
 * (by their centre) form a group, and the buttons in no group box form one
 * group per sheet. A group shares one linked cell, which holds the 1-based
 * position of the chosen button in the group (in z-order). Pure.
 */
import type { ControlSpec, ObjectSpec } from './model'

export interface Box { left: number; top: number; width: number; height: number }

export interface Placed {
  id: string
  spec: ObjectSpec
  box: Box
}

export interface OptionGroup {
  /** Group box id, or null for the sheet's loose buttons. */
  groupBox: string | null
  /** Option button ids in z-order. */
  members: string[]
  /** The group's linked cell: the first member that has one. */
  linkedCell: string | null
}

const isOption = (p: Placed): p is Placed & { spec: ControlSpec } => p.spec.type === 'control' && p.spec.kind === 'option'
const isGroupBox = (p: Placed): p is Placed & { spec: ControlSpec } => p.spec.type === 'control' && p.spec.kind === 'groupbox'

function inside(box: Box, outer: Box): boolean {
  const cx = box.left + box.width / 2
  const cy = box.top + box.height / 2
  return cx >= outer.left && cx <= outer.left + outer.width && cy >= outer.top && cy <= outer.top + outer.height
}

/** Groups of one sheet's objects (given in z-order, bottom first). */
export function optionGroups(objects: Placed[]): OptionGroup[] {
  const boxes = objects.filter(isGroupBox)
  const groups = new Map<string | null, OptionGroup>()
  for (const option of objects.filter(isOption)) {
    // The smallest group box around the button owns it.
    let owner: Placed | null = null
    for (const box of boxes) {
      if (!inside(option.box, box.box)) continue
      if (!owner || box.box.width * box.box.height < owner.box.width * owner.box.height) owner = box
    }
    const key = owner?.id ?? null
    const group = groups.get(key) ?? { groupBox: key, members: [], linkedCell: null }
    group.members.push(option.id)
    if (!group.linkedCell && option.spec.linkedCell) group.linkedCell = option.spec.linkedCell
    groups.set(key, group)
  }
  return [...groups.values()]
}

export function groupOf(groups: OptionGroup[], optionId: string): OptionGroup | null {
  return groups.find((group) => group.members.includes(optionId)) ?? null
}
