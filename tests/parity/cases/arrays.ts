import { c, type ParityCase } from './types'

/** Dynamic-array functions and LAMBDA helpers. An expected grid is what the formula spills. */
export const arrays: ParityCase[] = [
  // --- SEQUENCE / RANDARRAY ---
  c('=SEQUENCE(3)', [[1], [2], [3]]),
  c('=SEQUENCE(2,3)', [[1, 2, 3], [4, 5, 6]]),
  c('=SEQUENCE(2,2,10,5)', [[10, 15], [20, 25]]),
  c('=SEQUENCE(1,4,0,-1)', [[0, -1, -2, -3]]),
  c('=SUM(SEQUENCE(100))', 5050),
  c('=ROWS(RANDARRAY(3,2))', 3),
  c('=COLUMNS(RANDARRAY(3,2))', 2),
  c('=AND(RANDARRAY(4,4,5,9,TRUE)>=5,RANDARRAY(4,4,5,9,TRUE)<=9)', true),

  // --- FILTER / SORT / SORTBY / UNIQUE ---
  c('=FILTER(C2:C8,B2:B8="East")', [[10], [15], [30]]),
  c('=FILTER(A2:A8,C2:C8>20)', [['Banana'], ['Cherry']]),
  c('=FILTER(A2:C8,(B2:B8="West")*(C2:C8>10))', [['Banana', 'West', 20], ['Cherry', 'West', 25]]),
  c('=FILTER(A2:A8,(B2:B8="North")+(C2:C8=30))', [['Banana'], ['Date']]),
  c('=FILTER(C2:C8,C2:C8>100,"none")', 'none'),
  c('=FILTER(C2:C8,C2:C8>100)', '#CALC!'),
  c('=FILTER(J1:N1,J2:N2>250)', [['Q3', 'Q4', 'Total']]), // filtering columns
  c('=SUM(FILTER(C2:C8,A2:A8="Apple"))', 15),
  c('=SORT(C2:C8)', [[5], [8], [10], [15], [20], [25], [30]]),
  c('=SORT(C2:C8,1,-1)', [[30], [25], [20], [15], [10], [8], [5]]),
  c('=SORT({3,1,2},,,TRUE)', [[1, 2, 3]]),
  c('=INDEX(SORT(A2:C8,3,-1),1,1)', 'Banana'),
  c('=TAKE(SORT(A2:C8,3,-1),1)', [['Banana', 'East', 30]]),
  c('=SORT({"b";"A";"c"})', [['A'], ['b'], ['c']]), // text sorts without regard to case
  c('=SORTBY(A2:A8,C2:C8)', [['Apple'], ['Date'], ['Apple'], ['Cherry'], ['Banana'], ['Cherry'], ['Banana']]),
  c('=INDEX(SORTBY(A2:A8,C2:C8,-1),1)', 'Banana'),
  c('=SORTBY(C2:C8,A2:A8,1,C2:C8,-1)', [[10], [5], [30], [20], [25], [15], [8]]), // by product, then units descending
  c('=UNIQUE(A2:A8)', [['Apple'], ['Banana'], ['Cherry'], ['Date']]),
  c('=UNIQUE(B2:B8)', [['East'], ['West'], ['North']]),
  c('=UNIQUE(A2:A8,,TRUE)', 'Date'), // values that occur exactly once
  c('=UNIQUE({1,2,1,3},TRUE)', [[1, 2, 3]]),
  c('=COUNTA(UNIQUE(A2:A8))', 4),
  c('=SORT(UNIQUE(B2:B8))', [['East'], ['North'], ['West']]),

  // --- Shaping ---
  c('=TAKE({1,2,3;4,5,6;7,8,9},2)', [[1, 2, 3], [4, 5, 6]]),
  c('=TAKE({1,2,3;4,5,6;7,8,9},-1)', [[7, 8, 9]]),
  c('=TAKE({1,2,3;4,5,6;7,8,9},2,-2)', [[2, 3], [5, 6]]),
  c('=DROP({1,2,3;4,5,6;7,8,9},1)', [[4, 5, 6], [7, 8, 9]]),
  c('=DROP({1,2,3;4,5,6;7,8,9},1,1)', [[5, 6], [8, 9]]),
  c('=DROP({1,2,3;4,5,6;7,8,9},-2)', [[1, 2, 3]]),
  c('=VSTACK({1,2},{3,4})', [[1, 2], [3, 4]]),
  c('=VSTACK({1,2},{3})', [[1, 2], [3, '#N/A']]), // short rows are padded with #N/A
  c('=HSTACK({1;2},{3;4})', [[1, 3], [2, 4]]),
  c('=HSTACK(1,2,3)', [[1, 2, 3]]),
  c('=CHOOSECOLS({1,2,3;4,5,6},1,3)', [[1, 3], [4, 6]]),
  c('=CHOOSECOLS({1,2,3;4,5,6},-1)', [[3], [6]]),
  c('=CHOOSEROWS({1,2,3;4,5,6},2)', [[4, 5, 6]]),
  c('=TOCOL({1,2;3,4})', [[1], [2], [3], [4]]),
  c('=TOCOL({1,2;3,4},,TRUE)', [[1], [3], [2], [4]]),
  c('=TOROW({1,2;3,4})', [[1, 2, 3, 4]]),
  c('=WRAPROWS({1,2,3,4,5},2)', [[1, 2], [3, 4], [5, '#N/A']]),
  c('=WRAPCOLS({1,2,3,4,5},2)', [[1, 3, 5], [2, 4, '#N/A']]),
  c('=WRAPROWS({1,2,3},2,0)', [[1, 2], [3, 0]]),
  c('=EXPAND({1,2},2,3)', [[1, 2, '#N/A'], ['#N/A', '#N/A', '#N/A']]),
  c('=EXPAND({1,2},2,3,0)', [[1, 2, 0], [0, 0, 0]]),
  c('=TRANSPOSE({1,2,3})', [[1], [2], [3]]),

  // --- Text to arrays and back ---
  c('=TEXTSPLIT("a,b,c",",")', [['a', 'b', 'c']]),
  c('=TEXTSPLIT("a,b;c,d",",",";")', [['a', 'b'], ['c', 'd']]),
  c('=TEXTSPLIT("a,,b",",",,TRUE)', [['a', 'b']]),
  c('=TEXTSPLIT("a,b;c",",",";")', [['a', 'b'], ['c', '#N/A']]),
  c('=TEXTSPLIT("a,b;c",",",";",,,"-")', [['a', 'b'], ['c', '-']]),
  c('=TEXTSPLIT("a.b-c",{".","-"})', [['a', 'b', 'c']]),
  c('=ARRAYTOTEXT({1,2;3,4})', '1, 2, 3, 4'),
  c('=ARRAYTOTEXT({1,"a";TRUE,2},1)', '{1,"a";TRUE,2}'),
  c('=VALUETOTEXT("a",1)', '"a"'),
  c('=VALUETOTEXT(12)', '12'),

  // --- LET and LAMBDA ---
  c('=LET(x,5,y,x*2,x+y)', 15),
  c('=LET(a,C2:C4,SUM(a))', 45),
  c('=LET(rate,0.1,years,2,100*(1+rate)^years)', 121),
  c('=LET(x,2,LET(y,3,x*y))', 6),
  c('=LAMBDA(x,y,x*y)(3,4)', 12),
  c('=LAMBDA(x,x^2)(5)', 25),
  c('=LAMBDA(a,LAMBDA(b,a+b))(1)(2)', 3),
  c('=MAP({1,2,3},LAMBDA(x,x*2))', [[2, 4, 6]]),
  c('=MAP({1,2},{10,20},LAMBDA(a,b,a+b))', [[11, 22]]),
  c('=MAP(C2:C4,LAMBDA(u,IF(u>12,"hi","lo")))', [['lo'], ['hi'], ['hi']]),
  c('=REDUCE(0,{1,2,3,4},LAMBDA(a,b,a+b))', 10),
  c('=REDUCE(1,SEQUENCE(5),LAMBDA(a,b,a*b))', 120),
  c('=REDUCE("",{"a","b","c"},LAMBDA(a,b,a&b))', 'abc'),
  c('=SCAN(0,{1,2,3,4},LAMBDA(a,b,a+b))', [[1, 3, 6, 10]]),
  c('=SCAN(1,{2;3;4},LAMBDA(a,b,a*b))', [[2], [6], [24]]),
  c('=BYROW({1,2;3,4},LAMBDA(r,SUM(r)))', [[3], [7]]),
  c('=BYCOL({1,2;3,4},LAMBDA(col,MAX(col)))', [[3, 4]]),
  c('=BYROW({1,2;3,4},SUM)', [[3], [7]]), // a bare function name instead of a LAMBDA
  c('=BYCOL({1,2;3,4},SUM)', [[4, 6]]),
  c('=MAKEARRAY(2,3,LAMBDA(r,col,r*col))', [[1, 2, 3], [2, 4, 6]]),
  c('=MAP({1,-2,3},ABS)', [[1, 2, 3]]),
  c('=REDUCE(0,{1,2,3},SUM)', 6),
  c('=SCAN(0,{1,2,3},SUM)', [[1, 3, 6]]),
  c('=BYROW(C2:D4,MAX)', [[10], [20], [15]]),
  c('=MAP({1,2,3},LAMBDA(x,LET(y,x*2,y+1)))', [[3, 5, 7]]),
  c('=LET(a,{1,2,3},b,a*2,SUM(b))', 12),
  c('=LET(x,5,SUM(MAP({1,2},LAMBDA(v,v*x))))', 15),
  c('=LET(k,3,BYROW({1,2;3,4},LAMBDA(r,SUM(r)*k)))', [[9], [21]]),
  c('=REDUCE(0,{1,2,3},LAMBDA(acc,v,LET(sq,v*v,acc+sq)))', 14),
  c('=LET(f,LAMBDA(a,a*2),f(5))', 10), // a LAMBDA given a name by LET, then called
  c('=LET(f,LAMBDA(a,b,a+b),f(1,2)+f(3,4))', 10),
  c('=LET(x,2,LAMBDA(y,x*y)(3))', 6), // a LAMBDA called on the spot, using a LET name
  c('=LET(x,1,y,LET(x,10,x+1),x+y)', 12), // an inner LET may reuse an outer name
  c('=SUM(LAMBDA(x,x*{1,2,3})(2))', 12),
  c('=LAMBDA(x,y,IF(ISOMITTED(y),x,x+y))(5,)', 5),
  c('=LAMBDA(x,y,IF(ISOMITTED(y),x,x+y))(5)', 5), // trailing argument left off entirely
  c('=LAMBDA(x,y,IF(ISOMITTED(y),x,x+y))(5,2)', 7),

  // --- Array arithmetic and matrices ---
  c('={1,2,3}*2', [[2, 4, 6]]),
  c('={1,2}+{10;20}', [[11, 12], [21, 22]]),
  c('=SUM({1,2,3}*{4,5,6})', 32),
  c('=C2:C4*D2:D4', [[15], [10], [45]]),
  c('=MMULT({1,2;3,4},{5;6})', [[17], [39]]),
  c('=MUNIT(2)', [[1, 0], [0, 1]]),
  c('=MDETERM({1,2;3,4})', -2),
  c('=MINVERSE({4,7;2,6})', [[0.6, -0.7], [-0.2, 0.4]]),
  c('=FREQUENCY({79,85,78,85,50,81,95,88,97},{70,79,89})', [[1], [2], [4], [2]]),

  // --- The spill-range operator ---
  c('=SUM(AE2#)', 6), // AE2 holds =SEQUENCE(3)
  c('=ROWS(AE2#)', 3),

  // --- Grouping (see docs/function-coverage.md: label text is not verified against Excel) ---
  c('=GROUPBY(B2:B8,C2:C8,SUM)', [['East', 55], ['North', 8], ['West', 50], ['Total', 113]]),
  c('=GROUPBY(A2:A8,C2:C8,AVERAGE,,0)', [['Apple', 7.5], ['Banana', 25], ['Cherry', 20], ['Date', 8]]),
  c('=PIVOTBY(A2:A8,B2:B8,C2:C8,SUM,,0,,0)', [[null, 'East', 'North', 'West'], ['Apple', 10, null, 5], ['Banana', 30, null, 20], ['Cherry', 15, null, 25], ['Date', null, 8, null]]),
  c('=PERCENTOF(C2:C3,C2:C8)', 30 / 113),
  c('=TRIMRANGE(A1:F9)', [['Product', 'Region', 'Units', 'Price', 'Date'], ['Apple', 'East', 10, 1.5, 45306], ['Banana', 'West', 20, 0.5, 45332], ['Cherry', 'East', 15, 3, 45356], ['Apple', 'West', 5, 1.6, 45371], ['Banana', 'East', 30, 0.55, 45383], ['Cherry', 'West', 25, 3.2, 45400], ['Date', 'North', 8, 7, 45414]]),
]
