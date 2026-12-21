import type { TemplateInfo } from '../templates/builder'

/**
 * Catalog entry of the portfolio tracker (Finance › Templates, New from Template): it opens the
 * builder's dialog (./ui/PortfolioDialog.tsx). Kept apart so the template list does not load the
 * builder.
 */
export const portfolioInfo: TemplateInfo = {
  id: 'portfolio',
  title: 'Portfolio tracker',
  description: 'A guided builder: a Holdings table of buy and sell lots, a Portfolio sheet with quantity, FIFO cost basis, live (STOCKQUOTE) or manual prices, market value, unrealised and realised P&L and weights with a chart, and an optional 12-month performance block (volatility, Sharpe, drawdown, beta).',
  checks: [],
}
