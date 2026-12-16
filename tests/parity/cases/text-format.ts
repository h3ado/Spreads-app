import { c, type ParityCase } from './types'

/** TEXT with date, time and number format codes (Phase 7 wave T). 2024-07-04 is a Thursday. */
export const textFormat: ParityCase[] = [
  // --- Dates ---
  c('=TEXT(DATE(2024,7,4),"dddd, mmmm d, yyyy")', 'Thursday, July 4, 2024'),
  c('=TEXT(DATE(2024,7,4),"m/d/yyyy")', '7/4/2024'),
  c('=TEXT(DATE(2024,7,4),"dd.mm.yy")', '04.07.24'),
  c('=TEXT(DATE(2024,7,4),"mmm")', 'Jul'),
  c('=TEXT(DATE(2024,7,4),"mmmmm")', 'J'), // first letter of the month
  c('=TEXT(DATE(2024,7,4),"yy")', '24'),
  c('=TEXT(DATE(2024,7,4),"d")', '4'),
  c('=TEXT(DATE(2024,7,4),"ddd d mmm")', 'Thu 4 Jul'),
  c('=TEXT(DATE(2024,1,5),"yyyymmdd")', '20240105'),

  // --- Times ---
  c('=TEXT(TIME(9,5,7),"h:mm:ss")', '9:05:07'),
  c('=TEXT(TIME(9,5,7),"hh:mm")', '09:05'),
  c('=TEXT(TIME(21,5,0),"h:mm AM/PM")', '9:05 PM'),
  c('=TEXT(TIME(0,30,0),"h:mm AM/PM")', '12:30 AM'),
  c('=TEXT(TIME(13,0,0),"h AM/PM")', '1 PM'),
  c('=TEXT(TIME(9,5,7),"mm:ss")', '05:07'), // mm before ss is minutes
  c('=TEXT(2.75,"[h]:mm")', '66:00'),
  c('=TEXT(0.0625,"[mm]")', '90'), // elapsed minutes

  // --- Numbers ---
  c('=TEXT(1234.5678,"#,##0.00")', '1,234.57'),
  c('=TEXT(0.123,"0.00%")', '12.30%'),
  c('=TEXT(-1234.5,"#,##0.00;(#,##0.00)")', '(1,234.50)'),
  c('=TEXT(42,"000")', '042'),
  c('=TEXT(3.14159,"0.000")', '3.142'),
  c('=TEXT(1234567.891,"#,##0.0")', '1,234,567.9'),
  c('=TEXT(1500000,"0.0,,""M""")', '1.5M'), // two commas scale by a million
  c('=TEXT(0.07,"0%")', '7%'),
  c('=TEXT(12345,"0.0E+0")', '1.2E+4'),
  c('=TEXT(-0.5,"0.0")', '-0.5'),
  c('=TEXT(5,"""Qty: ""0")', 'Qty: 5'),
  c('=TEXT(1234.5,"#")', '1235'),
  c('=TEXT(7,"00.00")', '07.00'),
  c('=TEXT(123.456,"0.0#")', '123.46'),
  c('=TEXT(123.4,"0.0#")', '123.4'),
  c('=TEXT(1234,"[<1000]0;#,##0")', '1,234'), // a conditional section
  c('=TEXT(999,"[<1000]0;#,##0")', '999'),
]
