import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { createHeadlessEngine, type CellValue, type HeadlessEngine } from '../parity/engine'

/**
 * Technical indicators (src/functions/finance/indicators.ts) on the real engine, headless.
 * Expected values were computed outside the app by a separate plain-Python script written from
 * the definitions (Wilder RSI/ATR, SMA-seeded EMA, population-sd Bollinger), not by the code
 * under test, and pasted here.
 */

let engine: HeadlessEngine
beforeAll(() => {
  engine = createHeadlessEngine()
})
afterAll(() => engine.dispose())

const run = (...formulas: string[]) => engine.evaluateAll(formulas)
const one = async (formula: string) => (await run(formula))[0]
const NA = '#N/A'

/** Wilder's RSI example closes (StockCharts), oldest first. */
const P = [44.34, 44.09, 44.15, 43.61, 44.33, 44.83, 45.10, 45.42, 45.84, 46.08, 45.89, 46.03, 45.61, 46.28, 46.28, 46.00, 46.03, 46.41, 46.22, 45.64]
const column = (xs: number[]) => `{${xs.join(';')}}`
const PRICES = column(P)

/** Compares cell by cell: numbers to 1e-10 relative, anything else exactly. */
function expectClose(actual: CellValue[][] | CellValue[], expected: Array<number | string | Array<number | string>>) {
  const flat = (actual as unknown[]).flat() as CellValue[]
  const want = (expected as unknown[]).flat() as Array<number | string>
  expect(flat).toHaveLength(want.length)
  want.forEach((value, i) => {
    if (typeof value === 'number') {
      expect(typeof flat[i], `cell ${i}`).toBe('number')
      expect(Math.abs((flat[i] as number) - value), `cell ${i}: ${flat[i]} vs ${value}`).toBeLessThanOrEqual(1e-10 * Math.max(1, Math.abs(value)))
    } else {
      expect(flat[i], `cell ${i}`).toBe(value)
    }
  })
}

const RET = [NA, -0.005638249887235047, 0.0013608528010886634, -0.012231030577576463, 0.01650997477642746, 0.011279043537107958, 0.006022752621012817, 0.0070953436807095205, 0.009247027741083214, 0.005235602094240788, -0.0041232638888888395, 0.003050773589017286, -0.009124484032152935, 0.01468976101732089, 0.0, -0.006050129645635338, 0.0006521739130433968, 0.008255485552900232, -0.004093945270415844, -0.012548680225010767]
const LOGRET = [NA, -0.005654204818319192, 0.0013599276801227417, -0.012306445195293959, 0.016375166902287113, 0.011215909410385874, 0.006004688341284638, 0.007070290168779731, 0.009204535729071706, 0.005221943981151625, -0.004131787980893614, 0.003046129422408004, -0.009166367105540996, 0.014582911601866887, 0.0, -0.0060685058363809, 0.0006519613400549868, 0.008221595423934327, -0.004102348406849762, -0.012628079852359727]
const SMA5 = [NA, NA, NA, NA, 44.104, 44.202, 44.403999999999996, 44.658, 45.104, 45.454, 45.666000000000004, 45.852, 45.89, 45.977999999999994, 46.018, 46.04, 46.04, 46.2, 46.188, 46.06]
const EMA5 = [NA, NA, NA, NA, 44.104, 44.346000000000004, 44.59733333333334, 44.87155555555556, 45.19437037037038, 45.48958024691359, 45.623053497942394, 45.7587023319616, 45.7091348879744, 45.899423258649605, 46.02628217243307, 46.01752144828872, 46.02168096552582, 46.15112064368388, 46.17408042912259, 45.996053619415065]
const RSI5 = [NA, NA, NA, NA, NA, 61.835748792270444, 67.1858774662513, 72.82889079965607, 78.80794701986757, 81.68646769052445, 72.00755134174017, 74.76189319536775, 54.61120176955641, 70.4780395468702, 70.4780395468702, 57.380019673965904, 58.415069010933614, 69.9643931930951, 59.61619256409338, 38.10849339251255]
const RSI14 = [NA, NA, NA, NA, NA, NA, NA, NA, NA, NA, NA, NA, NA, NA, 70.46413502109705, 66.24961855355505, 66.48094183471265, 69.34685316290866, 66.29471265892624, 57.91502067008556]
const MACD_3_6_4 = [[NA, NA, NA], [NA, NA, NA], [NA, NA, NA], [NA, NA, NA], [NA, NA, NA], [0.24791666666666146, NA, NA], [0.3114583333333272, NA, NA], [0.3582291666666606, NA, NA], [0.41375744047618923, 0.3328404017857096, 0.08091703869047961], [0.4259093324829877, 0.37006797406462083, 0.05584135841836685], [0.32869081784499343, 0.35351711157676985, -0.024826293731776417], [0.2770140886392909, 0.32291590240177825, -0.045901813762487365], [0.12898467268878022, 0.24534341051657904, -0.11635873782779882], [0.2012620708937689, 0.227710874667455, -0.02644880377368608], [0.19832370298215807, 0.21595600599333623, -0.017632303011178158], [0.10894232830197836, 0.17315053491679308, -0.06420820661481472], [0.0678857904444925, 0.13104463712787284, -0.06315884668338034], [0.12495334257474866, 0.12860811930662316, -0.003654776731874504], [0.08676984796773013, 0.11187281077106595, -0.02510296280333582], [-0.06354852124444932, 0.04170427796485984, -0.10525279920930916]]
const BOLL_5_2 = [[NA, NA, NA], [NA, NA, NA], [NA, NA, NA], [NA, NA, NA], [44.104, 44.63550352773994, 43.572496472260056], [44.202, 44.99015226955202, 43.413847730447976], [44.403999999999996, 45.449493185056696, 43.3585068149433], [44.658, 45.92653616424602, 43.38946383575398], [45.104, 46.129951265899116, 44.07804873410088], [45.454, 46.37344330983482, 44.53455669016518], [45.666000000000004, 46.37746046973813, 44.954539530261876], [45.852, 46.318373241084856, 45.38562675891514], [45.89, 46.22057525618231, 45.559424743817694], [45.977999999999994, 46.42295393019952, 45.53304606980047], [46.018, 46.52418573666195, 45.51181426333805], [46.04, 46.531365444450465, 45.54863455554953], [46.04, 46.531365444450465, 45.54863455554953], [46.2, 46.51723808094238, 45.88276191905763], [46.188, 46.496648667581766, 45.87935133241824], [46.06, 46.573030213535226, 45.54696978646478]]
const BOLL_DEFAULT_LAST = [45.409000000000006, 47.11532822165022, 43.70267177834979]
const H = [48.70, 48.72, 48.90, 48.87, 48.82, 49.05, 49.20, 49.35, 49.92, 50.19]
const L = [47.79, 48.14, 48.39, 48.37, 48.24, 48.64, 48.94, 48.86, 49.50, 49.87]
const C = [48.16, 48.61, 48.75, 48.63, 48.74, 49.03, 49.07, 49.32, 49.91, 50.13]
const ATR3 = [NA, NA, 0.6666666666666666, 0.611111111111111, 0.6007407407407401, 0.5371604938271589, 0.44477366255144096, 0.45984910836762793, 0.5065660722450858, 0.44437738149672396]

describe('TA.RETURNS', () => {
  it('simple and log returns, first row #N/A', async () => {
    expectClose(await engine.evaluateArray(`=TA.RETURNS(${PRICES})`), RET)
    expectClose(await engine.evaluateArray(`=TA.RETURNS(${PRICES},TRUE)`), LOGRET)
  })

  it('round trip: compounding the returns gives back the last price', async () => {
    const [simple, log] = await run(
      `=${P[0]}*PRODUCT(1+DROP(TA.RETURNS(${PRICES}),1))`,
      `=${P[0]}*EXP(SUM(DROP(TA.RETURNS(${PRICES},TRUE),1)))`,
    ) as number[]
    expect(simple).toBeCloseTo(P[P.length - 1], 10)
    expect(log).toBeCloseTo(P[P.length - 1], 10)
  })

  it('log return = LN(1 + simple return)', async () => {
    expect(await one(`=MAX(ABS(DROP(TA.RETURNS(${PRICES},TRUE),1)-LN(1+DROP(TA.RETURNS(${PRICES}),1))))`)).toBeLessThan(1e-15)
  })

  it('a zero previous price is #DIV/0!, a negative ratio\'s log #NUM!', async () => {
    expect(await engine.evaluateArray('=TA.RETURNS({1;0;2})')).toEqual([[NA], [-1], ['#DIV/0!']])
    expect(await engine.evaluateArray('=TA.RETURNS({1;-1},TRUE)')).toEqual([[NA], ['#NUM!']])
  })
})

describe('TA.SMA and TA.EMA', () => {
  it('match the reference values, with n - 1 warm-up rows', async () => {
    expectClose(await engine.evaluateArray(`=TA.SMA(${PRICES},5)`), SMA5)
    expectClose(await engine.evaluateArray(`=TA.EMA(${PRICES},5)`), EMA5)
  })

  it('SMA equals AVERAGE over the window; EMA is seeded with it', async () => {
    const [sma, average, ema] = await run(
      `=INDEX(TA.SMA(${PRICES},7),20)`, `=AVERAGE(${column(P.slice(13))})`, `=INDEX(TA.EMA(${PRICES},7),7)`,
    ) as number[]
    expect(Math.abs(sma - average)).toBeLessThanOrEqual(1e-12 * average)
    expect(Math.abs(ema - P.slice(0, 7).reduce((a, b) => a + b) / 7)).toBeLessThanOrEqual(1e-12 * ema)
  })

  it('n = 1 is the prices; n truncates; n <= 0 is #NUM!', async () => {
    expect(await one(`=SUM(ABS(TA.SMA(${PRICES},1)-${PRICES}))`)).toBe(0)
    expect(await one(`=SUM(ABS(TA.EMA(${PRICES},1)-${PRICES}))`)).toBe(0)
    expectClose(await engine.evaluateArray(`=TA.SMA(${PRICES},5.9)`), SMA5)
    expect(await run(`=TA.SMA(${PRICES},0)`, `=TA.EMA(${PRICES},-3)`, `=TA.SMA(${PRICES},0.5)`)).toEqual(['#NUM!', '#NUM!', '#NUM!'])
  })

  it('a series shorter than n is #N/A on every row', async () => {
    expect(await engine.evaluateArray('=TA.SMA({1;2;3},4)')).toEqual([[NA], [NA], [NA]])
    expect(await engine.evaluateArray('=TA.EMA({1;2;3},4)')).toEqual([[NA], [NA], [NA]])
  })
})

describe('TA.RSI', () => {
  it('Wilder smoothing, n = 5 and the default 14', async () => {
    expectClose(await engine.evaluateArray(`=TA.RSI(${PRICES},5)`), RSI5)
    expectClose(await engine.evaluateArray(`=TA.RSI(${PRICES})`), RSI14)
  })

  it('100 with no losses (flat prices too)', async () => {
    expect(await engine.evaluateArray('=TA.RSI({1;2;3;4},2)')).toEqual([[NA], [NA], [100], [100]])
    expect(await engine.evaluateArray('=TA.RSI({5;5;5},2)')).toEqual([[NA], [NA], [100]])
    expect(await engine.evaluateArray('=TA.RSI({4;3;2},2)')).toEqual([[NA], [NA], [0]])
  })
})

describe('TA.MACD and TA.BOLLINGER', () => {
  it('MACD spills line, signal and histogram', async () => {
    expectClose(await engine.evaluateArray(`=TA.MACD(${PRICES},3,6,4)`), MACD_3_6_4)
    expect(await run(`=ROWS(TA.MACD(${PRICES}))`, `=COLUMNS(TA.MACD(${PRICES}))`)).toEqual([20, 3])
    // Defaults 12/26/9 need 26 prices before the line exists: every row is #N/A here.
    expect(await one(`=SUM(--ISNA(TA.MACD(${PRICES})))`)).toBe(60)
  })

  it('Bollinger bands use the population standard deviation', async () => {
    expectClose(await engine.evaluateArray(`=TA.BOLLINGER(${PRICES},5,2)`), BOLL_5_2)
    expectClose(await engine.evaluateArray(`=TAKE(TA.BOLLINGER(${PRICES}),-1)`), BOLL_DEFAULT_LAST)
    const [upper, pstdev] = await run(`=INDEX(TA.BOLLINGER(${PRICES},5,1),20,2)-INDEX(TA.BOLLINGER(${PRICES},5,1),20,1)`, `=STDEV.P(${column(P.slice(15))})`) as number[]
    expect(Math.abs(upper - pstdev)).toBeLessThan(1e-12)
    expect(await run(`=TA.BOLLINGER(${PRICES},5,-1)`, `=TA.BOLLINGER(${PRICES},0)`, `=TA.MACD(${PRICES},0)`)).toEqual(['#NUM!', '#NUM!', '#NUM!'])
  })
})

describe('TA.ATR', () => {
  it('true range with Wilder smoothing, the first ATR the mean of the first n TRs', async () => {
    expectClose(await engine.evaluateArray(`=TA.ATR(${column(H)},${column(L)},${column(C)},3)`), ATR3)
  })

  it('needs ranges of the same size', async () => {
    expect(await one(`=TA.ATR(${column(H)},${column(L.slice(1))},${column(C)},3)`)).toBe('#VALUE!')
    expect(await one(`=TA.ATR(${column(H)},${column(L)},${column(C)},0)`)).toBe('#NUM!')
  })
})

describe('series cells', () => {
  it('blank cells give blank rows and are skipped by the maths', async () => {
    // A1:A7 = 1, blank, 2, 3, blank, 4, 5
    await engine.set({ A1: 1, A3: 2, A4: 3, A6: 4, A7: 5 })
    expect(await engine.evaluateArray('=TA.SMA(A1:A7,2)')).toEqual([[NA], [null], [1.5], [2.5], [null], [3.5], [4.5]])
    const macd = await engine.evaluateArray('=TA.MACD(A1:A7,1,2,1)')
    expect(macd[1]).toEqual([null, null, null])
    expect(macd[4]).toEqual([null, null, null])
    expectClose([macd[0], macd[2], macd[3], macd[5], macd[6]], [[NA, NA, NA], [0.5, 0.5, 0], [0.5, 0.5, 0], [0.5, 0.5, 0], [0.5, 0.5, 0]])
    expect(await run('=ROWS(TA.RETURNS(A1:A9))')).toEqual([9])
  })

  it('all blanks is #N/A; text or booleans are #VALUE!; error cells pass through', async () => {
    expect(await run(
      '=TA.SMA(Z1:Z9,2)', '=TA.SMA({1;"x";3},2)', '=TA.RSI({1;TRUE;3},2)', '=TA.RETURNS({1;2;3}/{1;0;1})',
      '=TA.ATR({2;3},{1;2},{"a";2})',
    )).toEqual([NA, '#VALUE!', '#VALUE!', '#DIV/0!', '#VALUE!'])
  })

  it('a row of prices still gives a column', async () => {
    expect(await engine.evaluateArray('=TA.SMA({1,2,3},2)')).toEqual([[NA], [1.5], [2.5]])
  })
})
