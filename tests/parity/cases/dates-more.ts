import { c, serial, type ParityCase } from './types'

/**
 * More date cases (Phase 7 wave T). Expected values follow Excel's documented rules and were
 * worked out independently of this app (calendar counts by hand and with a separate script):
 * 2024-01-01 is a Monday, 2023-01-01 a Sunday, 2024-07-04 a Thursday.
 * NETWORKDAYS.INTL / WORKDAY.INTL weekend strings are seven 0/1 flags from Monday to Sunday.
 */
export const datesMore: ParityCase[] = [
  // --- EDATE / EOMONTH ---
  c('=EDATE(DATE(2024,2,29),12)', serial(2025, 2, 28)),
  c('=EDATE(DATE(2023,3,31),-1)', serial(2023, 2, 28)),
  c('=EDATE(DATE(2020,5,31),-3)', serial(2020, 2, 29)),
  c('=EDATE(DATE(2011,1,15),0)', serial(2011, 1, 15)),
  c('=EDATE(DATE(2011,1,15),-13)', serial(2009, 12, 15)),
  c('=EOMONTH(DATE(2011,1,1),0)', serial(2011, 1, 31)),
  c('=EOMONTH(DATE(2023,12,15),2)', serial(2024, 2, 29)),
  c('=EOMONTH(DATE(2024,3,31),-1)', serial(2024, 2, 29)),
  c('=EOMONTH(DATE(2011,1,1),12)', serial(2012, 1, 31)),
  c('=EOMONTH(DATE(2011,1,1),1.5)', serial(2011, 2, 28)), // months are truncated

  // --- NETWORKDAYS.INTL ---
  c('=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),1)', 23),
  c('=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),2)', 22), // Sunday and Monday
  c('=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),3)', 21), // Monday and Tuesday
  c('=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),7)', 23), // Friday and Saturday
  c('=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),12)', 26), // Monday only
  c('=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),17)', 27), // Saturday only
  c('=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),"0000011")', 23),
  c('=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),"1010100")', 17), // Monday, Wednesday, Friday off
  c('=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),"0000000")', 31),
  c('=NETWORKDAYS.INTL(DATE(2024,3,1),DATE(2024,3,31),"0000110")', 21),
  c('=NETWORKDAYS.INTL(DATE(2024,12,23),DATE(2025,1,3),1,{45651,45658})', 8), // holidays 12/25/2024 and 1/1/2025
  c('=NETWORKDAYS.INTL(DATE(2024,12,23),DATE(2025,1,3),"0000011",{45651,45652,45658})', 7),
  c('=NETWORKDAYS.INTL(DATE(2024,1,31),DATE(2024,1,1),"0000011")', -23),
  c('=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),"000001")', '#VALUE!'), // six flags
  c('=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,31),"0000012")', '#VALUE!'),

  // --- WORKDAY.INTL ---
  c('=WORKDAY.INTL(DATE(2024,1,1),10,1)', serial(2024, 1, 15)),
  c('=WORKDAY.INTL(DATE(2024,1,1),10,"0000011")', serial(2024, 1, 15)),
  c('=WORKDAY.INTL(DATE(2024,1,1),10,"0000110")', serial(2024, 1, 15)),
  c('=WORKDAY.INTL(DATE(2024,1,1),10,7)', serial(2024, 1, 15)),
  c('=WORKDAY.INTL(DATE(2024,1,1),10,11)', serial(2024, 1, 12)), // only Sunday off
  c('=WORKDAY.INTL(DATE(2024,1,1),-10,"0000011")', serial(2023, 12, 18)),
  c('=WORKDAY.INTL(DATE(2024,1,5),1,"0000011")', serial(2024, 1, 8)),
  c('=WORKDAY.INTL(DATE(2024,1,5),1,"0000111")', serial(2024, 1, 8)),
  c('=WORKDAY.INTL(DATE(2024,12,20),5,1,{45651,45652,45658})', serial(2024, 12, 31)),
  c('=WORKDAY.INTL(DATE(2024,1,1),20,"1111100")', serial(2024, 3, 10)), // weekends only
  c('=WORKDAY.INTL(DATE(2024,1,1),5,"1111111")', '#VALUE!'), // no working day at all

  // --- DATEDIF ---
  c('=DATEDIF(DATE(2020,2,29),DATE(2021,2,28),"Y")', 0),
  c('=DATEDIF(DATE(2020,1,15),DATE(2020,3,14),"M")', 1),
  c('=DATEDIF(DATE(2020,1,15),DATE(2020,3,15),"M")', 2),
  c('=DATEDIF(DATE(2019,12,25),DATE(2020,1,5),"D")', 11),
  c('=DATEDIF(DATE(2019,12,25),DATE(2021,1,5),"YM")', 0),
  c('=DATEDIF(DATE(2015,3,10),DATE(2020,7,20),"Y")', 5),
  c('=DATEDIF(DATE(2015,3,10),DATE(2020,7,20),"M")', 64),
  c('=DATEDIF(DATE(2015,3,10),DATE(2020,7,20),"YM")', 4),
  c('=DATEDIF(DATE(2015,3,10),DATE(2020,7,20),"MD")', 10),
  c('=DATEDIF(DATE(2015,3,10),DATE(2020,7,20),"YD")', 132),
  c('=DATEDIF(DATE(2020,1,1),DATE(2020,1,1),"D")', 0),
  c('=DATEDIF(DATE(2020,1,1),DATE(2020,12,31),"Y")', 0),
  c('=DATEDIF(DATE(2020,1,1),DATE(2021,1,1),"X")', '#NUM!'),

  // --- WEEKNUM / ISOWEEKNUM ---
  c('=WEEKNUM(DATE(2024,1,7),1)', 2), // a Sunday starts week 2 when weeks begin on Sunday
  c('=WEEKNUM(DATE(2024,1,7),2)', 1),
  c('=WEEKNUM(DATE(2024,1,7),11)', 1),
  c('=WEEKNUM(DATE(2024,1,7),12)', 2),
  c('=WEEKNUM(DATE(2024,1,7),13)', 2),
  c('=WEEKNUM(DATE(2024,1,7),14)', 2),
  c('=WEEKNUM(DATE(2024,1,7),15)', 2),
  c('=WEEKNUM(DATE(2024,1,7),16)', 2),
  c('=WEEKNUM(DATE(2024,1,7),17)', 2),
  c('=WEEKNUM(DATE(2023,12,31),1)', 53),
  c('=WEEKNUM(DATE(2023,12,31),2)', 53),
  c('=WEEKNUM(DATE(2022,1,2),1)', 2),
  c('=WEEKNUM(DATE(2022,1,2),2)', 1),
  c('=WEEKNUM(DATE(2024,1,7),3)', '#NUM!'),
  c('=WEEKNUM(DATE(2021,1,4),21)', 1),
  c('=ISOWEEKNUM(DATE(2020,12,31))', 53),
  c('=ISOWEEKNUM(DATE(2021,1,4))', 1),
  c('=ISOWEEKNUM(DATE(2026,1,1))', 1),
  c('=ISOWEEKNUM(DATE(2025,12,29))', 1),
  c('=ISOWEEKNUM(DATE(2027,1,1))', 53),
  c('=ISOWEEKNUM(DATE(2024,7,4))', 27),

  // --- DAYS360 methods ---
  c('=DAYS360(DATE(2011,1,31),DATE(2011,3,31),FALSE)', 60),
  c('=DAYS360(DATE(2011,1,15),DATE(2011,3,31))', 76), // US: an end on the 31st before a start on the 30th/31st moves to the 1st
  c('=DAYS360(DATE(2011,1,15),DATE(2011,3,31),TRUE)', 75), // European: the 31st is the 30th
  c('=DAYS360(DATE(2011,1,30),DATE(2011,12,31))', 330),
  c('=DAYS360(DATE(2011,1,30),DATE(2011,12,31),TRUE)', 330),
  c('=DAYS360(DATE(2011,12,31),DATE(2011,1,1))', -359),

  // --- YEARFRAC bases ---
  c('=YEARFRAC(DATE(2015,3,10),DATE(2016,6,20),0)', 460 / 360),
  c('=YEARFRAC(DATE(2015,3,10),DATE(2016,6,20),1)', 468 / 365.5), // over a year: average length of 2015 and 2016
  c('=YEARFRAC(DATE(2015,3,10),DATE(2016,6,20),2)', 1.3),
  c('=YEARFRAC(DATE(2015,3,10),DATE(2016,6,20),3)', 468 / 365),
  c('=YEARFRAC(DATE(2015,3,10),DATE(2016,6,20),4)', 460 / 360),
  c('=YEARFRAC(DATE(2023,1,1),DATE(2023,12,31),1)', 364 / 365),
  c('=YEARFRAC(DATE(2023,1,1),DATE(2023,12,31),2)', 364 / 360),
  c('=YEARFRAC(DATE(2024,1,1),DATE(2024,12,31),1)', 365 / 366),
  c('=YEARFRAC(DATE(2023,7,1),DATE(2024,3,1),1)', 244 / 366), // within a year that holds 29 Feb: 366
  c('=YEARFRAC(DATE(2023,1,1),DATE(2023,1,1),0)', 0),
]
