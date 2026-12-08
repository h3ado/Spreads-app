import { c, type ParityCase } from './types'

/** Conditional aggregates, SUBTOTAL/AGGREGATE, counting and database functions, over A1:E8 (see FIXTURE). */
export const aggregates: ParityCase[] = [
  // --- SUMIF(S) ---
  c('=SUMIF(B2:B8,"East",C2:C8)', 55),
  c('=SUMIF(C2:C8,">15")', 75),
  c('=SUMIF(A2:A8,"B*",C2:C8)', 50),
  c('=SUMIF(A2:A8,"<>Apple",C2:C8)', 98),
  c('=SUMIF(C2:C8,">=20",D2:D8)', 4.25),
  c('=SUMIF(B2:B8,"east",C2:C8)', 55), // criteria ignore case
  c('=SUMIF(C2:C8,10)', 10),
  c('=SUMIF(B2:B8,"South",C2:C8)', 0),
  c('=SUMIFS(C2:C8,B2:B8,"East",A2:A8,"Apple")', 10),
  c('=SUMIFS(C2:C8,B2:B8,"West",C2:C8,">10")', 45),
  c('=SUMIFS(C2:C8,E2:E8,">="&DATE(2024,3,1),E2:E8,"<"&DATE(2024,4,1))', 20),
  c('=SUMIFS(C2:C8,A2:A8,"?pple")', 15),
  c('=SUMIFS(C2:C8,B2:B8,"South")', 0),
  c('=SUMIFS(C2:C8,B2:B4,"East")', '#VALUE!'), // ranges must be the same size

  // --- COUNTIF(S) ---
  c('=COUNTIF(B2:B8,"East")', 3),
  c('=COUNTIF(C2:C8,">15")', 3),
  c('=COUNTIF(A2:A8,"*an*")', 2),
  c('=COUNTIF(C2:C8,"<>10")', 6),
  c('=COUNTIF(A2:A8,"apple")', 2),
  c('=COUNTIF(C2:C8,"<=8")', 2),
  c('=COUNTIFS(B2:B8,"East",C2:C8,">=15")', 2),
  c('=COUNTIFS(A2:A8,"Cherry",B2:B8,"West")', 1),
  c('=COUNTIFS(E2:E8,">"&DATE(2024,4,1))', 2),

  // --- AVERAGEIF(S), MAXIFS, MINIFS ---
  c('=AVERAGEIF(B2:B8,"East",C2:C8)', 18.333333333333332),
  c('=AVERAGEIF(C2:C8,">100")', '#DIV/0!'),
  c('=AVERAGEIFS(D2:D8,A2:A8,"Apple")', 1.55),
  c('=AVERAGEIFS(C2:C8,B2:B8,"West",A2:A8,"<>Apple")', 22.5),
  c('=AVERAGEIFS(C2:C8,B2:B8,"South")', '#DIV/0!'),
  c('=MAXIFS(C2:C8,B2:B8,"West")', 25),
  c('=MAXIFS(C2:C8,B2:B8,"South")', 0),
  c('=MINIFS(C2:C8,B2:B8,"East")', 10),
  c('=MINIFS(D2:D8,C2:C8,">10",B2:B8,"East")', 0.55),

  // --- SUMPRODUCT ---
  c('=SUMPRODUCT(C2:C8,D2:D8)', 230.5),
  c('=SUMPRODUCT((B2:B8="East")*C2:C8)', 55),
  c('=SUMPRODUCT(--(A2:A8="Apple"),C2:C8,D2:D8)', 23),
  c('=SUMPRODUCT((B2:B8="West")*(C2:C8>10)*D2:D8)', 3.7),
  c('=SUMPRODUCT({1,2,3})', 6),
  c('=SUMPRODUCT({1,2},{3,4,5})', '#VALUE!'),

  // --- SUBTOTAL and AGGREGATE ---
  c('=SUBTOTAL(9,C2:C8)', 113),
  c('=SUBTOTAL(1,C2:C8)', 16.142857142857142),
  c('=SUBTOTAL(2,A2:C8)', 7),
  c('=SUBTOTAL(3,A2:A8)', 7),
  c('=SUBTOTAL(4,C2:C8)', 30),
  c('=SUBTOTAL(5,C2:C8)', 5),
  c('=SUBTOTAL(6,G2:G4)', 6000),
  c('=SUBTOTAL(7,P2:P11)', 27.463915719843495),
  c('=SUBTOTAL(109,C2:C8)', 113),
  c('=SUBTOTAL(12,C2:C8)', '#VALUE!'),
  c('=SUM(R2:R6)', '#DIV/0!'),
  c('=AGGREGATE(9,6,R2:R6)', 80), // option 6 ignores error values
  c('=AGGREGATE(1,6,R2:R6)', 20),
  c('=AGGREGATE(2,6,R2:R6)', 4),
  c('=AGGREGATE(4,6,R2:R6)', 35),
  c('=AGGREGATE(5,6,R2:R6)', 5),
  c('=AGGREGATE(12,6,R2:R6)', 20),
  c('=AGGREGATE(14,6,R2:R6,2)', 25), // LARGE
  c('=AGGREGATE(15,6,R2:R6,1)', 5), // SMALL
  c('=AGGREGATE(9,4,R2:R6)', '#DIV/0!'), // option 4 ignores nothing

  // --- Counting and plain aggregates ---
  c('=COUNT(A2:D8)', 14),
  c('=COUNTA(A1:D8)', 32),
  c('=COUNTBLANK(A1:F8)', 8),
  c('=COUNT(1,"2",TRUE,"x")', 3), // typed arguments: numeric text and logicals count
  c('=COUNT(AC2:AC4)', 1), // in a range they do not
  c('=COUNTA(AC2:AC4)', 3),
  c('=SUM(AC2:AC4)', 10),
  c('=SUM(1,"2",TRUE)', 4),
  c('=SUM("x",1)', '#VALUE!'),
  c('=AVERAGE(C2:C8)', 16.142857142857142),
  c('=AVERAGEA(AC2:AC4)', 3.6666666666666665), // text counts as 0, TRUE as 1
  c('=MAX(C2:C8)-MIN(C2:C8)', 25),
  c('=MAXA(AC2:AC4)', 10),
  c('=PRODUCT(G2:G4)', 6000),
  c('=SUMSQ(3,4)', 25),
  c('=SUMX2MY2({2,3},{1,1})', 11),
  c('=SUMX2PY2({2,3},{1,1})', 15),
  c('=SUMXMY2({2,3},{1,1})', 5),
  c('=LARGE(C2:C8,2)', 25),
  c('=SMALL(C2:C8,2)', 8),
  c('=LARGE(C2:C8,8)', '#NUM!'),
  c('=RANK.EQ(15,C2:C8)', 4),
  c('=RANK.EQ(15,C2:C8,1)', 4),
  c('=RANK.AVG(2,{1,2,2,3})', 2.5),
  c('=RANK(99,C2:C8)', '#N/A'),

  // --- Database functions ---
  c('=DSUM(A1:D8,"Units",X1:X2)', 55),
  c('=DSUM(A1:D8,3,X1:X2)', 55),
  c('=DAVERAGE(A1:D8,"Units",X1:X2)', 18.333333333333332),
  c('=DCOUNT(A1:D8,"Units",X1:X2)', 3),
  c('=DCOUNTA(A1:D8,"Product",X1:X2)', 3),
  c('=DMAX(A1:D8,"Units",X1:X2)', 30),
  c('=DMIN(A1:D8,"Price",X1:X2)', 0.55),
  c('=DGET(A1:D8,"Units",Y1:Y2)', 8),
  c('=DGET(A1:D8,"Units",X1:X2)', '#NUM!'), // more than one record matches
  c('=DPRODUCT(A1:D8,"Units",X1:X2)', 4500),
]
