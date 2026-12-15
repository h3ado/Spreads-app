import type { TemplateInfo } from './builder'

/**
 * Catalog entries of the valuation builders (Finance › Templates, New from Template): each opens
 * its builder's dialog (./dcf.ts, ./comps.ts, ./lbo.ts). Kept apart so the template list does not
 * load the builders.
 */
export const dcfInfo: TemplateInfo = {
  id: 'dcf',
  title: 'DCF valuation',
  description: 'A guided builder: unlevered free cash flow on a timeline (or linked to a three-statement model), WACC from CAPM, Gordon growth and exit-multiple terminal values, equity bridge, value per share and sensitivity grids.',
  checks: [],
}

export const compsInfo: TemplateInfo = {
  id: 'comps',
  title: 'Trading comparables',
  description: 'A guided builder: a peer table with EV/Revenue, EV/EBITDA and P/E (LTM and NTM), statistics without n.m. values, and the implied valuation range of a target.',
  checks: [],
}

export const lboInfo: TemplateInfo = {
  id: 'lbo',
  title: 'LBO model',
  description: 'A guided builder: sources and uses, operating projections on a timeline (or linked to a three-statement model), debt tranches with amortisation and cash sweep, exit, IRR (XIRR) and MOIC, credit statistics and an entry × exit multiple grid.',
  checks: [],
}
