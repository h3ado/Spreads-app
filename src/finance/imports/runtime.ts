/** The bank import feature's lazy chunk: the service and its dialogs. */
import type { FUniver } from '@univerjs/presets'
import type { KeyedResourceStore } from '../../util/keyed-resource'
import { BankService } from './service'
import type { BankItem } from './store'
import { BankDialogHost } from './ui/BankDialogs'

export function startBank(api: FUniver, store: KeyedResourceStore<BankItem>): { service: BankService; host: BankDialogHost } {
  const service = new BankService(api, store)
  return { service, host: new BankDialogHost(service) }
}
