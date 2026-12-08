/**
 * Formulas used by the fuzzers (scripts/formula-fuzz.mjs in Node, scripts/formula-fuzz-browser.mjs
 * in the running app). Plain JavaScript with no imports so both can load it.
 *
 * Cells the formulas refer to: X1:Y3 holds the numbers 1-6, Z1 is empty.
 */

const ARGUMENTS = ['2', '"abc"', 'TRUE', 'Z1', 'X1:Y3', '#DIV/0!', '{1,2;3,4}']
const LAMBDA_ARGUMENT = 'LAMBDA(x,x)'

export function formulasFor(name) {
  const formulas = [`=${name}()`]
  const small = [...ARGUMENTS, LAMBDA_ARGUMENT]
  for (const a of small) formulas.push(`=${name}(${a})`)
  for (const a of small) for (const b of small) formulas.push(`=${name}(${a},${b})`)
  for (const a of ARGUMENTS) for (const b of ARGUMENTS) for (const c of ARGUMENTS) formulas.push(`=${name}(${a},${b},${c})`)
  return formulas
}

/** Text a user could plausibly type that is not a well-formed formula, plus lambda misuse. */
export const MALFORMED = [
  '=', '==', '=(', '=)', '=()', '=SUM(', '=SUM)', '=SUM(,)', '=SUM(,,,)', '=1+', '=*1', '=/', '=1 2', '=A1 B1',
  '=SUM(X1:X2 Y1:Y2)', '={1,2', '={}', '={1,2;3}', '={{1}}', '={1,{2}}', '=X1:', '=:X1', '=!X1', '=Sheet9!A1', "='x'!A1",
  "='", '=#REF!', '=#REF!+1', '=#NAME?', '="abc', '=""""', '=@X1', '=X1#', '=Z1#', '=--1', '=1%%', '=%', '=,', '=;', '=[1]Sheet1!A1',
  '=Table1[col]', '=[', '=]', '=$', '=X$', '=$X$', '=1e', '=1E+', '=.', '=..', '=1..2', '=TRUE()', '=PI(1)', '=SUM(1)(2)',
  '=(1,2)', '=1:2', '=X:X', '=1:1', '=X1:Y2:Z3', '=SUM(X:X,1:1)', '=NOSUCHFUNCTION()', '=NOSUCHFUNCTION(1,2)', '=nosuchname',
  '=X1048577', '=XFE1', '=A0', '=R1C1', '=INDIRECT("")', '=INDIRECT("!!")', '=INDIRECT("X1:")', '=OFFSET(X1,-5,-5)',
  '=OFFSET(X1,1e9,1e9)', '=INDEX(X1:Y3,99,99)', '=INDEX(X1:Y3,-1)', '=LET(x,,x)', '=LET(x,1,x,2,x)', '=LET(X1,1,X1)',
  '=LET(x,1,y)', '=LET(x,x,x)', '=LET("x",1,2)', '=LET(x,1,y,x+1,y)(1)', '=LAMBDA(x,x)(', '=LAMBDA(x,x)(1)(2)',
  '=LAMBDA(x,y,x+y)(1)', '=LAMBDA(x,x)(1,2)', '=LAMBDA(x,x)()', '=LAMBDA(1,2)', '=LAMBDA(x,x,x)(1,2)', '=LAMBDA("x",1)(1)',
  '=LAMBDA(X1,X1)(1)', '=LAMBDA(x,LAMBDA(y,x+y))(1)', '=LAMBDA(x,LAMBDA(y,x+y))(1)(2)', '=LAMBDA(x,x)(LAMBDA(y,y))',
  '=LAMBDA(x,x(1))(LAMBDA(y,y+1))', '=LAMBDA(f,f(f))(LAMBDA(g,1))', '=LAMBDA(x)(1)', '=LAMBDA()()', '=LAMBDA(x,x)+1',
  '=SUM(LAMBDA(x,x))', '=IF(LAMBDA(x,x),1,2)', '=MAP({1,2},LAMBDA(x))', '=MAP({1,2},1)', '=MAP({1,2},"x")', '=MAP({1,2},SUM)',
  '=MAP({1,2},LAMBDA(a,b,a+b))', '=MAP({1,2},{3,4,5},LAMBDA(a,b,a+b))', '=MAP(LAMBDA(a,a),{1,2})', '=MAP({1,2},LAMBDA(a,1/0))',
  '=MAP({1,2},LAMBDA(a,{1,2}))', '=REDUCE(0,{1,2},LAMBDA(a,a))', '=REDUCE(0,{1,2},LAMBDA(a,b,c,a))', '=REDUCE(0,{1,2},1)',
  '=REDUCE(,{1,2},LAMBDA(a,b,a+b))', '=REDUCE(0,,LAMBDA(a,b,a+b))', '=SCAN(0,{1,2},LAMBDA(a,a))', '=SCAN(0,{1,2},LAMBDA(a,b,{1,2}))',
  '=SCAN(,{1,2},LAMBDA(a,b,a+b))', '=BYROW({1,2;3,4},LAMBDA(a,b,a))', '=BYROW({1,2;3,4},LAMBDA(a,a))', '=BYROW({1,2;3,4},SUM)',
  '=BYROW({1,2;3,4},1)', '=BYCOL({1,2;3,4},LAMBDA(a,b,a))', '=BYCOL({1,2;3,4},LAMBDA(a,a))', '=BYCOL(1,LAMBDA(a,a))',
  '=MAKEARRAY(2,2,LAMBDA(r,r))', '=MAKEARRAY(2,2,LAMBDA(r,c,k,r))', '=MAKEARRAY(2,2,1)', '=MAKEARRAY(0,0,LAMBDA(r,c,1))',
  '=MAKEARRAY(-1,2,LAMBDA(r,c,1))', '=MAKEARRAY("a",2,LAMBDA(r,c,1))', '=MAKEARRAY(2,2,LAMBDA(r,c,{1,2}))',
  '=ISOMITTED()', '=ISOMITTED(1)', '=LAMBDA(x,y,ISOMITTED(y))(1)', '=LAMBDA(x,y,ISOMITTED(y))(1,)', '=IFS(1)', '=IFS(0,1)',
  '=SWITCH(,)', '=SWITCH(,,)', '=SWITCH({1,2},1)', '=CHOOSE(0)', '=CHOOSE(9,1)', '=CHOOSE({1,2},1,2)', '=IF(,,)', '=IF(1,,)',
  '=IFERROR(,)', '=IFERROR()', '=AND()', '=OR()', '=XOR()', '=NOT()', '=TRUE+', '=SUM(X1:Y3:Z9)', '=X1:Y3 Y1:Z3', '=(X1,Y1)',
  '=SUM((X1,Y1))', '=AREAS((X1,Y1))', '=INDEX((X1:X2,Y1:Y2),1,1,2)', '=INDEX((X1:X2,Y1:Y2),1,1,9)', '=X1:INDEX(X1:Y3,2,2)',
  '=SUM(X1:INDEX(X1:Y3,9,9))', '=TEXT(1,"[")', '=TEXT(1,"[$-")', '=TEXT(1,REPT("0",300))', '=TEXT(1e308,"0")', '=TEXT(-1,"yyyy")',
  '=VALUE("1e999")', '=1e308*10', '=-1e308*10', '=1/0', '=0/0', '=2^1024', '=(-8)^(1/3)', '=0^0', '=10^-400', '="a"+1', '=-"a"',
  '="a"&{1,2}', '={1,2}+{1,2,3}', '={1,2}*{1;2;3}', '={1,2}=X1:Y3', '=X1:Y3^X1:Y3', '=X1:Y3&""', '=1<>', '=<1', '=1<=>2', '=1=<2',
  '=SUMPRODUCT({1,2},{1,2,3})', '=MMULT({1,2},{1,2})', '=MINVERSE({1,2;2,4})', '=MINVERSE({1,2,3})', '=MDETERM({1,2,3})',
  '=TRANSPOSE()', '=FILTER({1,2},{0,0})', '=FILTER({1,2},{1})', '=SORT({1,2},9)', '=SORTBY({1,2},{1})', '=UNIQUE()', '=TAKE({1,2},0)',
  '=DROP({1,2},5,5)', '=VSTACK()', '=HSTACK()', '=TEXTSPLIT("a",)', '=TEXTSPLIT("a","")', '=TEXTBEFORE("a","")', '=TEXTAFTER("a","",0)',
  '=REGEXTEST("a","(")', '=REGEXEXTRACT("a","[")', '=REGEXREPLACE("a","(?<","")',
  '=DATE(99999,1,1)', '=DATE(-1,1,1)', '=TIME(-1,0,0)', '=EDATE(1,1e12)', '=WORKDAY(1,1e7)', '=NETWORKDAYS.INTL(1,2,"abc")',
  '=NETWORKDAYS.INTL(1,2,"1111111")', '=WORKDAY.INTL(1,1,"1111111")', '=DATEDIF(2,1,"d")', '=DATEDIF(1,2,"zz")', '=YEARFRAC(1,2,9)',
  '=IRR({1,2})', '=IRR({-1,0})', '=XIRR({-1,2},{1,1})', '=RATE(0,0,0)', '=NPER(0,0,0)', '=PMT(0,0,0)', '=CONVERT(1,"zz","yy")',
  '=BASE(1,99)', '=DEC2BIN(1e9)', '=HEX2DEC("zz")', '=CHAR(0)', '=CHAR(1e9)', '=UNICHAR(0)', '=UNICHAR(1114112)', '=CODE("")',
  '=REPT("a",-1)', '=REPT("a",40000)', '=MID("a",0,1)', '=LEFT("a",-1)', '=REPLACE("a",0,0,"b")', '=SUBSTITUTE("a","","b")',
  '=FIND("","")', '=SEARCH("[","a")', '=SEARCH("*","a")', '=COUNTIF(X1:Y3,"[")', '=COUNTIF(X1:Y3,">")', '=COUNTIF(X1:Y3,"<>")',
  '=SUMIF(X1:X3,"*(",Y1:Y9)', '=SUMIFS(X1:X3,Y1:Y2,1)', '=VLOOKUP(1,X1:Y3,0)', '=VLOOKUP(1,X1:Y3,99)', '=HLOOKUP(1,X1:Y3,-1)',
  '=XLOOKUP(1,X1:X3,Y1:Y2)', '=XLOOKUP(1,X1:X3,Y1:Y3,,9,9)', '=XMATCH(1,X1:Y3)', '=MATCH(1,X1:Y3,9)', '=LOOKUP(1,X1:Y3,Z1)',
  '=SUBTOTAL(999,X1:Y3)', '=AGGREGATE(99,99,X1:Y3)', '=AGGREGATE(14,6,X1:Y3)', '=CELL("zz",X1)', '=CELL("address")', '=INFO("zz")',
  '=ROW(1)', '=COLUMN("a")', '=ROWS(#REF!)', '=SHEET("nope")', '=FORMULATEXT(1)', '=ISREF(1)', '=N(X1:Y3)', '=T({1,2})', '=TYPE(X1:Y3)',
  '=ERROR.TYPE(1)', '=HYPERLINK()', '=HYPERLINK("")', '=IMAGE("")', '=IMAGE("javascript:alert(1)")', '=ENCODEURL(X1:Y3)',
  '=FILTERXML("<a>","//a")', '=FILTERXML("<a/>","[")', '=WEBSERVICE("")', '=WEBSERVICE("not a url")',
]

/**
 * Formulas that are valid but may take unbounded time or memory. Each runs alone, so a
 * hang is attributed to it. These probe resource limits rather than exceptions.
 */
export const HEAVY = [
  '=REGEXTEST("aaaaaaaaaaaaaaaaaaaaaaaaaaaa!","(a+)+$")', '=SEQUENCE(1048576)', '=SEQUENCE(5000,5000)', '=SEQUENCE(1e9)',
  '=MAKEARRAY(3000,3000,LAMBDA(r,c,1))', '=RANDARRAY(4000,4000)', '=REPT("abc",1e7)', '=REPT("a",1e9)', '=FACT(1e6)',
  '=COMBIN(1e9,5e8)', '=MUNIT(5000)', '=EXPAND(1,1e6,100)', '=SUM(SEQUENCE(1e7))', '=TEXTJOIN(",",TRUE,SEQUENCE(1e6))',
  '=REDUCE(0,SEQUENCE(1e6),LAMBDA(a,b,a+b))', '=X:X*X:X', '=SUM(A:XFD)', '=WORKDAY(1,1e9)', '=NETWORKDAYS(1,1e9)',
]
