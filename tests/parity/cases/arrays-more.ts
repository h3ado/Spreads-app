import { c, type ParityCase } from './types'

/** More dynamic-array cases (Phase 7 wave T), on the fixture in types.ts. An expected grid is what the formula spills. */
export const arraysMore: ParityCase[] = [
  // --- FILTER ---
  c('=FILTER(A2:A8,B2:B8="West")', [['Banana'], ['Apple'], ['Cherry']]),
  c('=FILTER(A2:A8,B2:B8="South","None")', 'None'),
  c('=FILTER(C2:C8,(C2:C8>=10)*(C2:C8<=20))', [[10], [20], [15]]),
  c('=FILTER(A2:B8,A2:A8="Apple")', [['Apple', 'East'], ['Apple', 'West']]),
  c('=ROWS(FILTER(A2:A8,C2:C8>=10))', 5),
  c('=FILTER(J2:N2,J1:N1<>"Total")', [[100, 200, 300, 400]]),
  c('=SUM(FILTER(C2:C8,B2:B8="West"))', 50),

  // --- SORT / SORTBY ---
  c('=SORT(A2:A8)', [['Apple'], ['Apple'], ['Banana'], ['Banana'], ['Cherry'], ['Cherry'], ['Date']]),
  c('=SORT(A2:A8,,-1)', [['Date'], ['Cherry'], ['Cherry'], ['Banana'], ['Banana'], ['Apple'], ['Apple']]),
  c('=SORT({5,2,9},1,1,TRUE)', [[2, 5, 9]]),
  c('=SORT({5,2,9},1,-1,TRUE)', [[9, 5, 2]]),
  c('=SORT(G2:H6,2)', [[50, 'fifty'], [40, 'forty'], [10, 'ten'], [30, 'thirty'], [20, 'twenty']]),
  c('=SORT({3;1;2})', [[1], [2], [3]]),
  c('=SORT({"b",2;"a",1},2)', [['a', 1], ['b', 2]]),
  c('=SORTBY(A2:A8,D2:D8,-1)', [['Date'], ['Cherry'], ['Cherry'], ['Apple'], ['Apple'], ['Banana'], ['Banana']]),
  c('=SORTBY({"a";"b";"c"},{3;1;2})', [['b'], ['c'], ['a']]),
  c('=SORTBY(J1:M1,J2:M2,-1)', [['Q4', 'Q3', 'Q2', 'Q1']]),
  c('=SORTBY(C2:C8,B2:B8,1,C2:C8,1)', [[10], [15], [30], [8], [5], [20], [25]]),

  // --- UNIQUE ---
  c('=UNIQUE({1;1;2;3;3})', [[1], [2], [3]]),
  c('=UNIQUE({1;1;2;3;3},,TRUE)', 2),
  c('=UNIQUE(B2:B8,,TRUE)', 'North'),
  c('=UNIQUE({"a","a","b"},TRUE)', [['a', 'b']]),
  c('=ROWS(UNIQUE(A2:B8))', 7),
  c('=ROWS(UNIQUE({1,2;1,2;3,4}))', 2),
  c('=UNIQUE({"A";"a";"b"})', [['A'], ['b']]), // not case-sensitive: the first spelling stays

  // --- SEQUENCE ---
  c('=SEQUENCE(3,1,5)', [[5], [6], [7]]),
  c('=SEQUENCE(2,2,0,0.5)', [[0, 0.5], [1, 1.5]]),
  c('=SEQUENCE(1,3,10,-5)', [[10, 5, 0]]),
  c('=SUM(SEQUENCE(10,1,1,2))', 100),

  // --- TAKE / DROP ---
  c('=TAKE(SEQUENCE(5),3)', [[1], [2], [3]]),
  c('=TAKE(SEQUENCE(5),-2)', [[4], [5]]),
  c('=TAKE({1,2,3;4,5,6},,1)', [[1], [4]]),
  c('=TAKE({1,2,3;4,5,6},,-1)', [[3], [6]]),
  c('=TAKE({1,2,3},0)', '#CALC!'), // an empty array
  c('=DROP(SEQUENCE(5),3)', [[4], [5]]),
  c('=DROP({1,2,3;4,5,6},,2)', [[3], [6]]),
  c('=DROP({1,2,3;4,5,6},0,-1)', [[1, 2], [4, 5]]),
  c('=DROP({1,2,3;4,5,6},3)', '#CALC!'), // dropping every row

  // --- CHOOSECOLS / CHOOSEROWS ---
  c('=CHOOSECOLS(A2:D3,2,4)', [['East', 1.5], ['West', 0.5]]),
  c('=CHOOSECOLS({1,2,3},3,1)', [[3, 1]]),
  c('=CHOOSECOLS({1,2,3},4)', '#VALUE!'),
  c('=CHOOSECOLS({1,2,3},0)', '#VALUE!'),
  c('=CHOOSEROWS({1,2;3,4;5,6},-1,1)', [[5, 6], [1, 2]]),

  // --- VSTACK / HSTACK ---
  c('=VSTACK(1,2,3)', [[1], [2], [3]]),
  c('=VSTACK({1,2},{3,4},{5,6})', [[1, 2], [3, 4], [5, 6]]),
  c('=VSTACK(J1:K1,J2:K2)', [['Q1', 'Q2'], [100, 200]]),
  c('=HSTACK({1,2},{3})', [[1, 2, 3]]),
  c('=HSTACK({1;2},{3})', [[1, 3], [2, '#N/A']]),
  c('=HSTACK("a",{1;2})', [['a', 1], ['#N/A', 2]]),
  c('=ROWS(VSTACK(A2:A8,A2:A3))', 9),

  // --- TOCOL / TOROW / WRAPROWS / WRAPCOLS ---
  c('=TOCOL({1,2,3})', [[1], [2], [3]]),
  c('=TOROW({1,2;3,4},,TRUE)', [[1, 3, 2, 4]]),
  c('=TOCOL({1,"a";2,"b"})', [[1], ['a'], [2], ['b']]),
  c('=WRAPROWS(SEQUENCE(6),3)', [[1, 2, 3], [4, 5, 6]]),
  c('=WRAPROWS({1,2,3,4,5,6,7},3,"-")', [[1, 2, 3], [4, 5, 6], [7, '-', '-']]),
  c('=WRAPCOLS(SEQUENCE(6),3)', [[1, 4], [2, 5], [3, 6]]),
  c('=WRAPROWS({1,2,3},0)', '#NUM!'),
]
