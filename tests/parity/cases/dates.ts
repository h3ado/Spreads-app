import { c, serial, type ParityCase } from './types'

/** Date and time functions. Dates are compared as serial numbers. */
export const dates: ParityCase[] = [
  // --- Building and splitting dates ---
  c('=DATE(2008,1,2)', serial(2008, 1, 2)),
  c('=DATE(2008,14,2)', serial(2009, 2, 2)), // month overflow rolls into the next year
  c('=DATE(2008,1,-15)', serial(2007, 12, 16)),
  c('=DATE(108,1,2)', serial(2008, 1, 2)), // years below 1900 are added to 1900
  c('=DATE(2024,2,29)', 45351),
  c('=DATE(1900,3,1)', 61), // the 1900 leap-year quirk Excel keeps for Lotus compatibility
  c('=DATE(-1,1,1)', '#NUM!'),
  c('=YEAR(45351)', 2024),
  c('=MONTH(45351)', 2),
  c('=DAY(45351)', 29),
  c('=DATEVALUE("8/22/2011")', serial(2011, 8, 22)),
  c('=DATEVALUE("2011-08-22")', serial(2011, 8, 22)),
  c('=DATEVALUE("22-AUG-2011")', serial(2011, 8, 22)),
  c('=DATEVALUE("not a date")', '#VALUE!'),
  c('=TIME(12,0,0)', 0.5),
  c('=TIME(16,48,10)', 0.7001157407407408),
  c('=TIME(27,0,0)', 0.125), // hours wrap past 24
  c('=TIMEVALUE("2:24 AM")', 0.1),
  c('=TIMEVALUE("6:45 PM")', 0.78125),
  c('=HOUR(0.75)', 18),
  c('=MINUTE(0.7001157407407408)', 48),
  c('=SECOND(0.7001157407407408)', 10),
  c('=DAYS(DATE(2021,3,15),DATE(2021,2,1))', 42),
  c('=DAYS360(DATE(2011,1,30),DATE(2011,2,1))', 1),
  c('=DAYS360(DATE(2011,1,1),DATE(2011,12,31))', 360),
  c('=DAYS360(DATE(2011,1,31),DATE(2011,3,31),TRUE)', 60),

  // --- Months ---
  c('=EDATE(DATE(2011,1,15),1)', serial(2011, 2, 15)),
  c('=EDATE(DATE(2011,1,15),-1)', serial(2010, 12, 15)),
  c('=EDATE(DATE(2011,1,31),1)', serial(2011, 2, 28)), // clamps to the month's last day
  c('=EDATE(DATE(2024,1,31),1)', serial(2024, 2, 29)),
  c('=EDATE(DATE(2011,1,15),2.9)', serial(2011, 3, 15)), // months are truncated
  c('=EOMONTH(DATE(2011,1,1),1)', serial(2011, 2, 28)),
  c('=EOMONTH(DATE(2011,1,1),-3)', serial(2010, 10, 31)),
  c('=EOMONTH(DATE(2024,2,10),0)', serial(2024, 2, 29)),

  // --- Working days ---
  c('=WORKDAY(DATE(2008,10,1),151)', serial(2009, 4, 30)),
  c('=WORKDAY(DATE(2008,10,1),151,{39778,39786,39834})', serial(2009, 5, 5)), // holidays 11/26/2008, 12/4/2008, 1/21/2009
  c('=WORKDAY(DATE(2024,3,1),-5)', serial(2024, 2, 23)),
  c('=WORKDAY(DATE(2024,3,2),0)', serial(2024, 3, 2)),
  c('=NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1))', 110),
  c('=NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1),DATE(2012,11,22))', 109),
  c('=NETWORKDAYS(DATE(2012,10,1),DATE(2013,3,1),{41235,41247,41295})', 107), // 11/22/2012, 12/4/2012, 1/21/2013
  c('=NETWORKDAYS(DATE(2013,3,1),DATE(2012,10,1))', -110),
  c('=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31))', 22),
  c('=NETWORKDAYS.INTL(DATE(2006,2,28),DATE(2006,1,31))', -21),
  c('=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),7,{38719,38733})', 22), // weekend Fri+Sat; holidays 1/2 and 1/16
  c('=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,2,1),"0010001",{38719,38733})', 20), // weekend Wed+Sun
  c('=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31),11)', 26), // weekend Sunday only
  c('=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31),"1111111")', 0),
  c('=NETWORKDAYS.INTL(DATE(2006,1,1),DATE(2006,1,31),8)', '#NUM!'),
  c('=WORKDAY.INTL(DATE(2012,1,1),90,11)', 41013),
  c('=WORKDAY.INTL(DATE(2012,1,1),30,17)', serial(2012, 2, 5)),
  c('=WORKDAY.INTL(DATE(2012,1,1),30,"0000011")', 40949),
  c('=WORKDAY.INTL(DATE(2012,1,1),30,0)', '#NUM!'),

  // --- Year fractions and differences ---
  c('=YEARFRAC(DATE(2012,1,1),DATE(2012,7,30))', 0.5805555555555556), // 0.58055556
  c('=YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),0)', 0.5805555555555556),
  c('=YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1)', 0.5765027322404371), // 0.57650273
  c('=YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),2)', 0.5861111111111111),
  c('=YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),3)', 0.5780821917808219), // 0.57808219
  c('=YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),4)', 0.5805555555555556),
  c('=YEARFRAC(DATE(2011,1,31),DATE(2012,2,29),0)', 1.0805555555555555),
  c('=YEARFRAC(DATE(2010,1,1),DATE(2013,1,1),1)', 3.0006844626967832), // average year of 365.25 days across 2010-2013
  c('=YEARFRAC(DATE(2012,7,30),DATE(2012,1,1),3)', 0.5780821917808219), // argument order does not matter
  c('=YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),5)', '#NUM!'),
  c('=DATEDIF(DATE(2001,1,1),DATE(2003,1,1),"Y")', 2),
  c('=DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"D")', 440),
  c('=DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"M")', 14),
  c('=DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"YM")', 2),
  c('=DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"YD")', 75),
  c('=DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"MD")', 14),
  c('=DATEDIF(DATE(2002,8,15),DATE(2001,6,1),"D")', '#NUM!'),

  // --- Weeks ---
  c('=WEEKDAY(DATE(2008,2,14))', 5),
  c('=WEEKDAY(DATE(2008,2,14),2)', 4),
  c('=WEEKDAY(DATE(2008,2,14),3)', 3),
  c('=WEEKDAY(DATE(2008,2,14),11)', 4),
  c('=WEEKDAY(DATE(2008,2,14),16)', 6),
  c('=WEEKNUM(DATE(2012,3,9))', 10),
  c('=WEEKNUM(DATE(2012,3,9),2)', 11),
  c('=WEEKNUM(DATE(2021,1,1),21)', 53), // system 21 is ISO week numbering
  c('=WEEKNUM(DATE(2012,1,1),1)', 1),
  c('=ISOWEEKNUM(DATE(2012,3,9))', 10),
  c('=ISOWEEKNUM(DATE(2021,1,1))', 53),
  c('=ISOWEEKNUM(DATE(2024,12,30))', 1),
  c('=ISOWEEKNUM(DATE(2016,1,3))', 53),
]
