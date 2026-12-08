import { c, type ParityCase } from './types'

/** Lookup and reference functions, against the table in A1:E8 and the keys in G2:H6 (see FIXTURE). */
export const lookup: ParityCase[] = [
  // --- VLOOKUP / HLOOKUP ---
  c('=VLOOKUP("Cherry",A2:D8,3,FALSE)', 15),
  c('=VLOOKUP("cherry",A2:D8,3,FALSE)', 15), // text matches without regard to case
  c('=VLOOKUP("Zed",A2:D8,2,FALSE)', '#N/A'),
  c('=VLOOKUP("B*",A2:D8,3,FALSE)', 20), // wildcards work in exact mode
  c('=VLOOKUP(35,G2:H6,2,TRUE)', 'thirty'), // largest key not above the value
  c('=VLOOKUP(35,G2:H6,2)', 'thirty'), // approximate is the default
  c('=VLOOKUP(50,G2:H6,2)', 'fifty'),
  c('=VLOOKUP(999,G2:H6,2)', 'fifty'),
  c('=VLOOKUP(5,G2:H6,2,TRUE)', '#N/A'), // below the first key
  c('=VLOOKUP("Apple",A2:D8,5,FALSE)', '#REF!'), // column outside the table
  c('=VLOOKUP("Apple",A2:D8,0,FALSE)', '#VALUE!'),
  c('=HLOOKUP("Q3",J1:N2,2,FALSE)', 300),
  c('=HLOOKUP("Total",J1:N2,2,FALSE)', 1000),
  c('=HLOOKUP("Q9",J1:N2,2,FALSE)', '#N/A'),
  c('=HLOOKUP("Q1",J1:N2,3,FALSE)', '#REF!'),

  // --- INDEX / MATCH ---
  c('=INDEX(A2:D8,3,1)', 'Cherry'),
  c('=INDEX(C2:C8,MATCH("Cherry",A2:A8,0))', 15),
  c('=INDEX(A2:D8,MATCH("Date",A2:A8,0),MATCH("Price",A1:D1,0))', 7),
  c('=INDEX({1,2;3,4},2,1)', 3),
  c('=SUM(INDEX(C2:D8,0,1))', 113), // row 0 means the whole column
  c('=ROWS(INDEX(A2:D8,0,2))', 7),
  c('=INDEX(C2:C8,9)', '#REF!'),
  c('=MATCH(30,G2:G6,0)', 3),
  c('=MATCH(35,G2:G6,1)', 3),
  c('=MATCH(35,G2:G6)', 3),
  c('=MATCH(5,G2:G6,1)', '#N/A'),
  c('=MATCH("b*",A2:A8,0)', 2),
  c('=MATCH("Date",A2:A8,0)', 7),
  c('=MATCH(25,{50,40,30,20,10},-1)', 3), // descending: smallest value not below 25

  // --- XLOOKUP / XMATCH ---
  c('=XLOOKUP("Banana",A2:A8,C2:C8)', 20),
  c('=XLOOKUP("Zed",A2:A8,C2:C8,"none")', 'none'),
  c('=XLOOKUP("Zed",A2:A8,C2:C8)', '#N/A'),
  c('=XLOOKUP(35,G2:G6,H2:H6,,-1)', 'thirty'), // exact or next smaller
  c('=XLOOKUP(35,G2:G6,H2:H6,,1)', 'forty'), // exact or next larger
  c('=XLOOKUP(35,G2:G6,H2:H6)', '#N/A'), // exact is the default
  c('=XLOOKUP("B*",A2:A8,C2:C8,,2)', 20), // wildcard mode
  c('=XLOOKUP("Banana",A2:A8,C2:C8,,0,-1)', 30), // search last to first
  c('=XLOOKUP(30,G2:G6,H2:H6,,0,2)', 'thirty'), // binary search, ascending
  c('=XLOOKUP(5,G2:G6,H2:H6,,-1)', '#N/A'),
  c('=XLOOKUP(55,G2:G6,H2:H6,,1)', '#N/A'),
  c('=XLOOKUP("Apple",A2:A8,B2:C8)', [['East', 10]]), // a row of results spills
  c('=XLOOKUP("Q2",J1:N1,J2:N2)', 200), // works across a row too
  c('=XMATCH("Cherry",A2:A8)', 3),
  c('=XMATCH(35,G2:G6,-1)', 3),
  c('=XMATCH(35,G2:G6,1)', 4),
  c('=XMATCH("Cherry",A2:A8,0,-1)', 6),
  c('=XMATCH("?herry",A2:A8,2)', 3),
  c('=XMATCH("Zed",A2:A8)', '#N/A'),

  // --- OFFSET / INDIRECT / CHOOSE / LOOKUP ---
  c('=OFFSET(A1,2,1)', 'West'),
  c('=SUM(OFFSET(C2,1,0,3,1))', 40),
  c('=ROWS(OFFSET(A1,0,0,5,2))', 5),
  c('=COLUMNS(OFFSET(A1,0,0,5,2))', 2),
  c('=OFFSET(A1,-1,0)', '#REF!'),
  c('=INDIRECT("C2")', 10),
  c('=SUM(INDIRECT("C2:C4"))', 45),
  c('=INDIRECT("R2C3",FALSE)', 10),
  c('=INDIRECT("C"&3)', 20),
  c('=INDIRECT("Sheet1!C3")', 20),
  c('=INDIRECT("not a reference")', '#REF!'),
  c('=CHOOSE(2,"a","b","c")', 'b'),
  c('=CHOOSE(1.9,"a","b")', 'a'), // the index is truncated
  c('=CHOOSE(4,"a","b","c")', '#VALUE!'),
  c('=CHOOSE(0,"a","b")', '#VALUE!'),
  c('=SUM(CHOOSE(2,C2:C3,C4:C5))', 20),
  c('=LOOKUP(35,G2:G6,H2:H6)', 'thirty'),
  c('=LOOKUP(35,G2:G6)', 30),
  c('=LOOKUP(5,G2:G6,H2:H6)', '#N/A'),
  c('=LOOKUP("Banana",A2:A4,C2:C4)', 20),

  // --- Addresses and shapes ---
  c('=ROW(C5)', 5),
  c('=COLUMN(C5)', 3),
  c('=ROWS(A2:D8)', 7),
  c('=COLUMNS(A2:D8)', 4),
  c('=ADDRESS(2,3)', '$C$2'),
  c('=ADDRESS(2,3,2)', 'C$2'),
  c('=ADDRESS(2,3,3)', '$C2'),
  c('=ADDRESS(2,3,4)', 'C2'),
  c('=ADDRESS(2,3,1,FALSE)', 'R2C3'),
  c('=ADDRESS(2,3,1,TRUE,"Budget")', 'Budget!$C$2'),
  c('=TRANSPOSE({1,2;3,4})', [[1, 3], [2, 4]]),
  c('=ISREF(A1)', true),
  c('=ISREF("A1")', false),
  c('=FORMULATEXT(R4)', '=1/0'),
]
