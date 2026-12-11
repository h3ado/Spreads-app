import { IAuthzIoService, UserManagerService } from '@univerjs/core'
import { describe, expect, it } from 'vitest'
import { univerUserId } from '../../src/collab/session'
import { createHeadlessEngine } from '../parity/engine'

// Univer's open-source permission service only lets user ids that start with "Owner" edit.
// Signing in to collaboration used to set the plain account id, and every workbook then
// refused new sheets ("You do not have permission to operate the worksheet").
describe('collaboration user id seen by Univer', () => {
  it('keeps owner rights after signing in', async () => {
    const engine = createHeadlessEngine()
    const injector = (engine.univerAPI as unknown as { _injector: { get<T>(token: unknown): T } })._injector
    const users = injector.get<UserManagerService>(UserManagerService)
    const authz = injector.get<{ allowed(params: unknown): Promise<Array<{ allowed: boolean }>> }>(IAuthzIoService)
    const ask = async () => (await authz.allowed({ objectID: 'no-rule', objectType: 2, actions: [1] })).map((r) => r.allowed)

    users.setCurrentUser({ userID: 'acct-123', name: 'Alice', avatar: '' })
    expect((await ask()).every(Boolean)).toBe(false)

    users.setCurrentUser({ userID: univerUserId('acct-123'), name: 'Alice', avatar: '' })
    expect((await ask()).every(Boolean)).toBe(true)
  })
})
