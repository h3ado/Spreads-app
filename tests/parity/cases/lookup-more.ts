import { c, type ParityCase } from './types'

/**
 * More lookup cases (Phase 7 wave T): XLOOKUP and XMATCH match modes, search modes, wildcards
 * and the not-found argument; INDEX/MATCH edge cases. Same fixture as lookup.ts; the MATCH
 * cases over {25,38,40,41} are Microsoft's MATCH examples.
 */
export const lookupMore: ParityCase[] = [
  // --- XLOOKUP ---
  c('=XLOOKUP("Cherry",A2:A8,C2:C8)', 15),
  c('=XLOOKUP("Cherry",A2:A8,C2:C8,,0,-1)', 25), // last to first finds the later Cherry
  c('=XLOOKUP("Apple",A2:A8,B2:B8,,0,-1)', 'West'),
  c('=XLOOKUP("Date",A2:A8,D2:D8)', 7),
  c('=XLOOKUP("date",A2:A8,D2:D8)', 7), // not case-sensitive
  c('=XLOOKUP("Zed",A2:A8,C2:C8,0)', 0), // if_not_found can be a number
  c('=XLOOKUP("Q5",J1:N1,J2:N2,"missing")', 'missing'),
  c('=XLOOKUP(40,G2:G6,H2:H6)', 'forty'),
  c('=XLOOKUP(45,G2:G6,H2:H6,,-1)', 'forty'),
  c('=XLOOKUP(45,G2:G6,H2:H6,,1)', 'fifty'),
  c('=XLOOKUP(10,G2:G6,H2:H6,,-1)', 'ten'), // an exact match wins in either direction
  c('=XLOOKUP(60,G2:G6,H2:H6,,-1)', 'fifty'),
  c('=XLOOKUP(0,G2:G6,H2:H6,,1)', 'ten'),
  c('=XLOOKUP(25,G2:G6,H2:H6,"none",1)', 'thirty'),
  c('=XLOOKUP("*rry",A2:A8,C2:C8,,2)', 15),
  c('=XLOOKUP("*rry",A2:A8,C2:C8,,2,-1)', 25),
  c('=XLOOKUP("?ate",A2:A8,C2:C8,,2)', 8),
  c('=XLOOKUP("Ch*",A2:A8,B2:B8,,0)', '#N/A'), // exact mode: * is an ordinary character
  c('=XLOOKUP(40,G2:G6,H2:H6,,0,2)', 'forty'), // binary search, ascending
  c('=XLOOKUP(20,{50;40;30;20;10},{"a";"b";"c";"d";"e"},,0,-2)', 'd'), // binary search, descending
  c('=XLOOKUP("Q4",J1:N1,J2:N2)', 400),
  c('=XLOOKUP("Banana",A2:A8,C2:D8)', [[20, 0.5]]),
  c('=SUM(XLOOKUP("Cherry",A2:A8,C2:D8))', 18),
  c('=XLOOKUP("Banana",A2:A8,C2:C8)*2', 40),
  c('=XLOOKUP(TRUE,C2:C8>20,A2:A8)', 'Banana'), // first row with more than 20 units
  c('=XLOOKUP(TRUE,C2:C8>20,A2:A8,,0,-1)', 'Cherry'),

  // --- XMATCH ---
  c('=XMATCH("Banana",A2:A8)', 2),
  c('=XMATCH("Banana",A2:A8,0,-1)', 5),
  c('=XMATCH(40,G2:G6)', 4),
  c('=XMATCH(45,G2:G6,-1)', 4),
  c('=XMATCH(45,G2:G6,1)', 5),
  c('=XMATCH(5,G2:G6,1)', 1),
  c('=XMATCH(55,G2:G6,1)', '#N/A'),
  c('=XMATCH(5,G2:G6,-1)', '#N/A'),
  c('=XMATCH("*e",A2:A8,2)', 1),
  c('=XMATCH("*e",A2:A8,2,-1)', 7),
  c('=XMATCH("B?nana",A2:A8,2)', 2),
  c('=XMATCH("Q3",J1:N1)', 3),
  c('=XMATCH(30,G2:G6,0,2)', 3),
  c('=XMATCH(30,{50,40,30,20,10},0,-2)', 3),
  c('=XMATCH({"Cherry","Date"},A2:A8)', [[3, 7]]),

  // --- INDEX / MATCH ---
  c('=INDEX(A2:D8,7,4)', 7),
  c('=INDEX(A2:D8,2,0)', [['Banana', 'West', 20, 0.5]]), // column 0 means the whole row
  c('=SUM(INDEX(C2:D8,0,2))', 17.35),
  c('=INDEX(J1:N2,2,3)', 300),
  c('=INDEX(J2:N2,4)', 400), // one row: the single index is the column
  c('=INDEX(A2:D8,8,1)', '#REF!'),
  c('=INDEX(A2:D8,1,5)', '#REF!'),
  c('=MATCH("Banana",A2:A8,0)', 2),
  c('=MATCH("BANANA",A2:A8,0)', 2),
  c('=MATCH("*rry",A2:A8,0)', 3),
  c('=MATCH("?pple",A2:A8,0)', 1),
  c('=MATCH(41,G2:G6,1)', 4),
  c('=MATCH(50,G2:G6,1)', 5),
  c('=MATCH(100,G2:G6)', 5),
  c('=MATCH(41,{50,40,30,20,10},-1)', 1),
  c('=MATCH(60,{50,40,30,20,10},-1)', '#N/A'),
  c('=MATCH("Q4",J1:N1,0)', 4),
  c('=MATCH(39,{25,38,40,41},1)', 2),
  c('=MATCH(41,{25,38,40,41},0)', 4),
  c('=MATCH(40,{25,38,40,41},-1)', '#N/A'), // match_type -1 needs descending order
  c('=INDEX(H2:H6,MATCH(35,G2:G6,1))', 'thirty'),
  c('=INDEX(A2:A8,MATCH(MAX(C2:C8),C2:C8,0))', 'Banana'),
  c('=INDEX(A2:A8,MATCH(MIN(C2:C8),C2:C8,0))', 'Apple'),
  c('=INDEX(C2:C8,MATCH(1,(A2:A8="Cherry")*(B2:B8="West"),0))', 25), // two conditions
]
