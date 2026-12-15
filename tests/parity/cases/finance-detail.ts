import { c, ITERATIVE_TOLERANCE, serial, type ParityCase } from './types'

/**
 * Financial functions, second pass (Phase 6): edge cases and the coupon schedule.
 *
 * Sources, per case:
 *  - [doc]  Microsoft's function reference: the example, or a rule its text states
 *           ("If fraction is 0, DOLLARDE returns #DIV/0!"), with the value recomputed
 *           from the documented formula to full precision.
 *  - [calc] Not printed by Microsoft. Computed independently of this app from the
 *           function's documented definition (scratch scripts, not the code under test),
 *           in cases where the conventions leave no room for doubt: actual/actual coupon
 *           periods, a settlement on a coupon date, closed-form annuities.
 * Coupon dates are EDATE(maturity, -k*12/frequency), on month ends when the maturity is one;
 * settlement on a coupon date starts a new period.
 */
export const financeDetail: ParityCase[] = [
  // --- Coupon dates: the five bases on Microsoft's example dates [doc / calc] ---
  c('=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,2)', 180),
  c('=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,3)', 182.5),
  c('=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,4)', 180),
  c('=COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),2,0)', 70),
  c('=COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),2,2)', 71),
  c('=COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),2,3)', 71),
  c('=COUPDAYBS(DATE(2011,1,25),DATE(2011,11,15),2,4)', 70),
  c('=COUPDAYSNC(DATE(2011,1,25),DATE(2011,11,15),2,0)', 110),
  c('=COUPDAYSNC(DATE(2011,1,25),DATE(2011,11,15),2,3)', 110),
  c('=COUPDAYSNC(DATE(2011,1,25),DATE(2011,11,15),2,4)', 110),
  c('=COUPNUM(DATE(2011,1,25),DATE(2011,11,15),2,0)', 2),
  c('=COUPNUM(DATE(2011,1,25),DATE(2011,11,15),1,0)', 1),
  c('=COUPNCD(DATE(2011,1,25),DATE(2011,11,15),4,3)', serial(2011, 2, 15)),
  c('=COUPPCD(DATE(2011,1,25),DATE(2011,11,15),4,3)', serial(2010, 11, 15)),
  // February month end: 30/360 US counts it as the 30th, 30E/360 does not [calc].
  c('=COUPDAYBS(DATE(2011,3,15),DATE(2011,8,31),2,0)', 15),
  c('=COUPDAYBS(DATE(2011,3,15),DATE(2011,8,31),2,4)', 17),
  c('=COUPDAYBS(DATE(2011,3,15),DATE(2011,8,31),2,1)', 15),
  c('=COUPPCD(DATE(2011,3,15),DATE(2011,8,31),2,0)', serial(2011, 2, 28)),
  // Settlement on a coupon date starts the period [calc].
  c('=COUPDAYBS(DATE(2011,5,15),DATE(2011,11,15),2,1)', 0),
  c('=COUPPCD(DATE(2011,5,15),DATE(2011,11,15),2,1)', serial(2011, 5, 15)),
  c('=COUPNCD(DATE(2011,5,15),DATE(2011,11,15),2,1)', serial(2011, 11, 15)),
  c('=COUPNUM(DATE(2011,5,15),DATE(2011,11,15),2,1)', 1),
  // Month-end maturity: every coupon is on a month end [calc].
  c('=COUPPCD(DATE(2011,5,30),DATE(2015,11,30),2,1)', serial(2010, 11, 30)),
  c('=COUPNCD(DATE(2011,5,30),DATE(2015,11,30),2,1)', serial(2011, 5, 31)),
  c('=COUPDAYSNC(DATE(2011,5,30),DATE(2015,11,30),2,1)', 1),
  // A 2016-02-29 maturity: 2011-02-28 is a coupon date (Univer 1.6.3 put it in the period before) [calc].
  c('=COUPPCD(DATE(2011,2,28),DATE(2016,2,29),2,1)', serial(2011, 2, 28)),
  c('=COUPNCD(DATE(2011,2,28),DATE(2016,2,29),2,1)', serial(2011, 8, 31)),
  c('=COUPDAYBS(DATE(2011,2,28),DATE(2016,2,29),2,1)', 0),
  c('=COUPDAYS(DATE(2011,2,28),DATE(2016,2,29),2,1)', 184),
  c('=COUPDAYS(DATE(2011,2,28),DATE(2016,2,29),1,1)', 366),
  c('=COUPNUM(DATE(2011,2,28),DATE(2016,2,29),2,1)', 10),
  // A maturity on the 30th: coupons come back to the 30th after February (Univer 1.6.3 drifted to the 28th) [calc].
  c('=COUPNCD(DATE(2011,3,15),DATE(2013,8,30),2,1)', serial(2011, 8, 30)),
  c('=COUPDAYS(DATE(2011,3,15),DATE(2013,8,30),2,1)', 183),
  c('=COUPDAYS(DATE(2011,3,15),DATE(2013,8,30),4,1)', 91),
  c('=COUPNCD(DATE(2013,3,15),DATE(2014,11,29),4,1)', serial(2013, 5, 29)),
  c('=COUPNUM(DATE(2011,8,29),DATE(2013,8,30),2,1)', 5),
  c('=COUPNUM(DATE(2011,8,29),DATE(2013,8,30),4,1)', 9),
  // Argument rules [doc]: frequency must be 1, 2 or 4; basis 0-4; settlement before maturity.
  c('=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),3,1)', '#NUM!'),
  c('=COUPDAYS(DATE(2011,1,25),DATE(2011,11,15),2,5)', '#NUM!'),
  c('=COUPNCD(DATE(2011,11,15),DATE(2011,1,25),2,1)', '#NUM!'),

  // --- PRICE, YIELD, DURATION, MDURATION over the schedule ---
  // Actual/actual (basis 1), where E, A and DSC are all actual days [calc, PRICE's documented formula].
  c('=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,1)', 94.63544920787723),
  c('=PRICE(DATE(2011,1,25),DATE(2011,11,15),0.0575,0.065,100,2,1)', 99.41073784959414),
  c('=PRICE(DATE(2011,3,15),DATE(2013,8,30),0.0575,0.065,100,2,1)', 98.31716848886882),
  c('=PRICE(DATE(2011,2,28),DATE(2016,2,29),0.0575,0.065,100,2,1)', 96.84160184483181),
  c('=PRICE(DATE(2011,3,15),DATE(2016,2,29),0.0575,0.065,100,4,1)', 96.84061855592756),
  // YIELD inverts PRICE [calc].
  c('=YIELD(DATE(2011,3,15),DATE(2013,8,30),0.0575,98.31716848886882,100,2,1)', 0.065, ITERATIVE_TOLERANCE),
  c('=YIELD(DATE(2011,2,28),DATE(2016,2,29),0.0575,96.84160184483181,100,2,1)', 0.065, ITERATIVE_TOLERANCE),
  c('=YIELD(DATE(2011,1,25),DATE(2011,11,15),0.0575,99.41073784959414,100,2,1)', 0.065, ITERATIVE_TOLERANCE),
  // Settlement on a coupon date: ten whole half-years, coupon 4 a period at 4.5% a period [calc, closed form].
  c('=DURATION(DATE(2011,2,28),DATE(2016,2,29),0.08,0.09,2,0)', 4.198878302270434),
  c('=MDURATION(DATE(2011,2,28),DATE(2016,2,29),0.08,0.09,2,0)', 4.018065361024339),
  c('=PRICE(DATE(2008,2,15),DATE(2017,11,15),-0.01,0.065,100,2,0)', '#NUM!'), // [doc] rate < 0
  c('=YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,0,100,2,0)', '#NUM!'), // [doc] pr <= 0
  c('=DURATION(DATE(2018,7,1),DATE(2048,1,1),0.08,0.09,3,1)', '#NUM!'), // [doc] frequency

  // --- ACCRINT, odd-period bonds [doc examples; values from the documented formulas] ---
  c('=ACCRINT(DATE(2008,3,5),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0,FALSE)', 15.555555555555555), // 15.555556
  c('=ACCRINT(DATE(2008,4,5),DATE(2008,8,31),DATE(2008,5,1),0.1,1000,2,0,TRUE)', 7.222222222222222), // 7.2222222
  c('=ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1)', 113.59771747407883), // $113.60
  c('=ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0575,84.5,100,2,0)', 0.07724554159781749, ITERATIVE_TOLERANCE), // 7.72%
  c('=ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,2,0)', 99.87828601472134), // $99.88
  c('=ODDLYIELD(DATE(2008,4,20),DATE(2008,6,15),DATE(2007,12,24),0.0375,99.875,100,2,0)', 0.045192235629169165, ITERATIVE_TOLERANCE), // 4.52%

  // --- Treasury bills [doc rules] ---
  c('=TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0)', '#NUM!'),
  c('=TBILLYIELD(DATE(2008,3,31),DATE(2008,3,31),98)', '#NUM!'),
  c('=TBILLPRICE(DATE(2008,3,31),DATE(2009,6,1),0.09)', '#NUM!'), // more than a year
  c('=TBILLEQ(DATE(2008,3,31),DATE(2009,6,1),0.09)', '#NUM!'),

  // --- Dated cash flows ---
  // Dates are truncated to whole days [doc]: these are 365 days apart, so XIRR = IRR of yearly flows.
  c('=XIRR({-1000,500,600},{39448.7,39813.2,40178.9})', 0.0639410298049854, ITERATIVE_TOLERANCE),
  c('=XNPV(0.1,{-1000,1100},{39448.9,39813.1})', 0),
  // A negative guess is accepted (Univer 1.6.3 refused any guess below 0) [calc, closed form].
  c('=XIRR({-1000,500,600},{39448,39813,40178},-0.5)', 0.0639410298049854, ITERATIVE_TOLERANCE),
  c('=XIRR({-10,1},{39448,39813},-0.5)', -0.9, ITERATIVE_TOLERANCE),
  c('=XIRR({-10,1},{39448,39813},-1)', '#NUM!'),
  c('=XIRR({-1000,500},{39448,39813,40178})', '#NUM!'), // [doc] different sizes
  c('=XIRR({-1000,500,600},{39448,39813,40178},"a")', '#VALUE!'),
  // IRR: guess, and no change of sign [doc].
  c('=IRR({-100,50,60},0.5)', 0.0639410298049854, ITERATIVE_TOLERANCE),
  c('=IRR({-100,-50,-60})', '#NUM!'),
  // NPV: in a range only numbers count; typed numbers, numeric text and logicals count [doc].
  c('=NPV(0.1,AB2:AC4)', 9.09090909090909),
  c('=NPV(0.1,100,"200",TRUE)', 256.94966190833964),
  // MIRR: needs a positive and a negative flow [doc]; a rate of -100% divides by zero in the documented formula [calc].
  c('=MIRR({120000,39000},0.1,0.12)', '#DIV/0!'),
  c('=MIRR({-120000,39000},0.1,0.12)', -0.675),
  c('=MIRR({-120000,39000,30000},-1,0.12)', '#DIV/0!'),
  c('=MIRR({-120000,39000,30000},0.1,-1)', '#DIV/0!'),

  // --- Annuities with payments at the start of each period (type 1) [calc, closed forms] ---
  c('=PMT(0.1,10,1000,0,1)', -147.95035898410137),
  c('=PMT(0.1,10,1000,500,1)', -176.47099302160663),
  c('=IPMT(0.1,1,10,1000,0,1)', 0),
  c('=IPMT(0.1,2,10,1000,0,1)', -85.20496410158987),
  c('=PPMT(0.1,2,10,1000,0,1)', -62.745394882511505),
  c('=CUMIPMT(0.09/12,360,125000,13,24,1)', -11052.339583871806),
  c('=CUMPRINC(0.09/12,360,125000,13,24,1)', -927.1534723780392),
  c('=CUMIPMT(0.09/12,360,125000,1,1,1)', 0),
  c('=CUMPRINC(0.09/12,360,125000,1,1,1)', -998.2910880208206),
  // [doc] rules: periods from 1 to nper, start <= end, type 0 or 1, pv > 0.
  c('=CUMIPMT(0.09/12,360,125000,0,1,0)', '#NUM!'),
  c('=CUMIPMT(0.09/12,360,125000,24,13,0)', '#NUM!'),
  c('=CUMIPMT(0.09/12,360,125000,13,24,2)', '#NUM!'),
  c('=CUMIPMT(0.09/12,360,-125000,13,24,0)', '#NUM!'),
  c('=IPMT(0.1,0,10,1000)', '#NUM!'),
  c('=IPMT(0.1,11,10,1000)', '#NUM!'),
  c('=PV(0,10,-100)', 1000),
  c('=FV(0,10,-100,-1000)', 2000),
  c('=NPER(0,-100,1000)', 10),
  c('=NPER(0.1,-50,1000)', '#NUM!'), // the payment never covers the interest
  c('=EFFECT(0.1,12.9)', 0.10471306744129683), // [doc] npery is truncated
  c('=NOMINAL(0.1,12.9)', 0.09568968514684517),
  c('=EFFECT(0.1,0.5)', '#NUM!'), // [doc] npery < 1

  // --- Depreciation ---
  // VDB's no_switch: TRUE stays on declining balance; FALSE switches to straight line [calc].
  c('=VDB(2400,0,10,0,10,2,TRUE)', 2142.3019622399997),
  c('=VDB(2400,0,10,0,10,2,FALSE)', 2400),
  c('=VDB(2400,0,10,6,10,2,TRUE)', 371.4475622400001),
  c('=VDB(2400,0,10,6,10,2,FALSE)', 629.1456),
  c('=VDB(2400,0,10,6.5,7.5,2,TRUE)', 113.24620800000005),
  c('=VDB(2400,0,10,6.5,7.5,2,FALSE)', 157.28640000000007),
  c('=SYD(30000,7500,10,11)', '#NUM!'),
  c('=DB(1000000,100000,6,8,7)', '#NUM!'), // [doc] period past life (+1 with a part first year)
  c('=DB(1000000,100000,6,1,13)', '#NUM!'), // [doc] month > 12
  c('=DDB(2400,300,10,11)', '#NUM!'),

  // --- Fractional dollars, growth [doc rules] ---
  c('=DOLLARDE(1.02,0)', '#DIV/0!'),
  c('=DOLLARDE(1.02,-1)', '#NUM!'),
  c('=DOLLARDE(1.02,16.9)', 1.125), // fraction truncated
  c('=DOLLARFR(1.125,0.5)', '#DIV/0!'),
  c('=DOLLARDE(1.1,10)', 1.1),
  c('=DOLLARFR(1.0625,8)', 1.05),
  c('=PDURATION(0,100,200)', '#NUM!'),
  c('=PDURATION(0.1,-100,200)', '#NUM!'),
  c('=RRI(0,100,200)', '#NUM!'),

  // --- YEARFRAC on February month ends and across New Year [calc, Excel's basis rules] ---
  // Basis 1 up to a year: 366 when a 29 February falls in the period (or ends it), else 365
  // (D. A. Wheeler's analysis of Excel for OpenFormula). Univer 1.6.3 averaged the two years (365.5).
  c('=YEARFRAC(DATE(2011,7,1),DATE(2012,3,1),1)', 244 / 366),
  c('=YEARFRAC(DATE(2011,12,31),DATE(2012,1,1),1)', 1 / 365),
  c('=YEARFRAC(DATE(2012,3,1),DATE(2013,2,28),1)', 364 / 365),
  c('=YEARFRAC(DATE(2012,2,29),DATE(2013,2,28),1)', 365 / 366),
  c('=YEARFRAC(DATE(2011,2,28),DATE(2012,2,29),0)', 1),
  c('=YEARFRAC(DATE(2011,2,28),DATE(2012,2,29),4)', 361 / 360),
  c('=YEARFRAC(DATE(2011,3,1),DATE(2012,2,29),1)', 365 / 366),
  c('=YEARFRAC(DATE(2011,1,31),DATE(2011,3,31),0)', 60 / 360),
  c('=YEARFRAC(DATE(2011,1,29),DATE(2011,3,31),0)', 62 / 360),
]
